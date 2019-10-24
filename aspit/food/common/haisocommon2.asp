<!-- haisocommon2 Rev 12.6.12 -->
<%
'************************************************************************
'*  ファイル名	: haisocommon2.asp
'*  機能概要	: 配送情報取得部の共通関数(発注入力全般)
'*  備考		: 新ビューで食材切替、新単価開始データが縦持ちになったことへの対応バージョン。
'*				: 新ビューに対応した発注機能についてはhaisocommon.aspからこちらに移行する。
'*				: 現状、仕入先別・食材別発注入力が対応。
'*  更新履歴	: Rev 12.1.31 haisocommon.aspから移植 by 鈴木
'*              : Rev 12.2.14 cfGetSql_ShiiresakiSelectBox_Of_SearchCondition追加 by 田坂
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*              : Rev 14.2.12 新受発注対応（配送パターンCD追加） by 土井
'************************************************************************
'共通変数宣言
Dim agstrNouhinTbl()		'納品日設定WK
Dim agstrMeisaiTbl()		'食材配列
Dim agstrToday				'本日度(発注入力日)
Dim agstrVirtualDay			'仮想発注日
Dim agintNGFoodDispFlg      '"1":発注不可な食材も取得する
Dim agintMobileFlg          '"1":携帯発注時


'共通定数宣言
'検索SQL添字(afDataGet)
Const COMM_SYOKUCD = 0
Const COMM_SYOKUNM = 1
Const COMM_DAICD = 2
Const COMM_DAINM = 3
Const COMM_CHUCD = 4
Const COMM_HAISOCD = 5
Const COMM_HAISONM = 6
Const COMM_BUNRUICD = 7
Const COMM_YUSEN = 8
Const COMM_HAISO_PTN = 9
'Const COMM_NEW_SHIIREDAY = 10 廃止
'旧仕入先情報
Const COMM_SHIIRECD= 10
Const COMM_KIKAKU = 11
Const COMM_IRISU = 12
Const COMM_HACHUTANI = 13
Const COMM_TANKATANI = 14
Const COMM_TORISTA = 15
Const COMM_TORIEND = 16
Const COMM_STA = 17
Const COMM_END = 18
'Const COMM_TANKASTA = 18 廃止
Const COMM_HONBU_TANKA = 19
'Const COMM_HONBU_NEWTANKA = 20 廃止
Const COMM_TANPO_TANKA = 20
'Const COMM_TANPO_NEWTANKA = 22 廃止
'新仕入先情報(旧情報+12) 新仕入先情報は廃止
'振替情報
Const COMM_HONBU_IRISU = 21
Const COMM_HONBU_HACHUTANI = 22
Const COMM_HONBU_TANKATANI = 23
Const COMM_HONBU_NEW_HURIDAY = 24
Const COMM_HONBU_HURIKAE_TANKA = 25
Const COMM_HONBU_HURIKAE_KBN = 26
Const COMM_HONBU_NEW_HURIKAE_TANKA = 27
Const COMM_HONBU_NEW_HURIKAE_KBN = 28
'半製品情報
Const COMM_HANSEIHIN_KBN = 29
Const COMM_HANSEIHIN_GENKA = 30
'科目CD
Const COMM_KAMOKUCD = 31

'gh\hf170\meisaicommon.aspで設定しているが、haisocommon2.aspで未使用
''配送パターンCD
'Const COMM_HAISOU_PTCD = 32

'食材ｶﾅ名（gh\ghf020\common\vbscript.aspで設定）
Const COMM_SYOKUNM_KANA = 33

'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★　仕入先情報取得　★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★

function cfGetShiireHaisoInfo(pKigyo,pTenpo,rHaisoInfo,pShiire,pEigyo,pKbn,pPtn)
'************************************************************************
'*  関数名　　: cfGetShiireHaisoInfo() 
'*  版数　　　: 001
'*  機能概要　: 仕入先の配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pShiire:仕入先CD, pEigyo:営業所CD, pKbn:当日納品区分, pPtn:配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: rHaisoInfo:配送ﾊﾟﾀｰﾝ, 成功時:SQL_SUCCESS, 失敗時:SQL_NG, ﾃﾞｰﾀ無:SQL_DATA_NONE
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/10/04 Ver 002 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xResult			'検索結果
Dim xTemp			'Temp

	erase rHaisoInfo
	'仕入先の配送ﾊﾟﾀｰﾝ取得
	xSql = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
	xSql = xSql & ",IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) 納品日1"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) 納品日2"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) 納品日3"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) 納品日4"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) 納品日5"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) 納品日6"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) 納品日7"
	xSql = xSql & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
	xSql = xSql & ",M_店舗仕入先選択.優先順位"
	xSql = xSql & ",M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
	if pShiire<>"" then
		xSql = xSql & " AND 仕入先CD=" & pShiire
	end if
	xSql = xSql & ") M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & pKigyo 
	if pShiire<>"" then
		xSql = xSql & " AND 仕入先CD=" & pShiire
	end if
	xSql = xSql & ") M_企業仕入先"
	xSql = xSql & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xSql = xSql & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,0 配送ﾊﾟﾀｰﾝCD FROM M_企業仕入先 LEFT JOIN M_配送基本"
	xSql = xSql & "                   ON M_企業仕入先.企業CD=M_配送基本.企業CD AND M_企業仕入先.仕入先CD=M_配送基本.仕入先CD WHERE M_企業仕入先.企業CD=" & pKigyo
	xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM "
	
	xSql = xSql & "            (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xSql = xSql & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xSql = xSql & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
	xSql = xSql & "            LEFT JOIN (SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xSql = xSql & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
	xSql = xSql & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xSql = xSql & "      UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
	xSql = xSql & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
	
'	M_配送基本 WHERE 企業CD=" & pKigyo
	xSql = xSql & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本地区"
	xSql = xSql & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xSql = xSql & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
	xSql = xSql & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
	xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xSql = xSql & ") TBL_配送"
	xSql = xSql & "        ON M_店舗仕入先選択.企業CD=TBL_配送.企業CD"
	xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=TBL_配送.仕入先CD"
	xSql = xSql & " LEFT JOIN "
'	xSql = xSql & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo
	xSql = xSql & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xSql = xSql & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xSql = xSql & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日1,7) 納品日1"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日2,1) 納品日2"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日3,2) 納品日3"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日4,3) 納品日4"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日5,4) 納品日5"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日6,5) 納品日6"
	xSql = xSql & "        ,IsNull(M_配送基本.納品日7,6) 納品日7"
	xSql = xSql & "  FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xSql = xSql & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
	xSql = xSql & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xSql = xSql & " UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "

	xSql = xSql & ") TBL_企業配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
	xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_企業配送.仕入先CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
	xSql = xSql & ") TBL_営業所配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_営業所配送.企業CD"
	xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_営業所配送.仕入先CD"
	xSql = xSql & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xSql = xSql & ") TBL_店舗配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
	xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_店舗配送.仕入先CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_仕入先配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & pKigyo 
	xSql = xSql & ") M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & "        ON TBL_配送.企業CD=M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & "       AND TBL_配送.仕入先CD=M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
	if pEigyo<>"" then
		xSql = xSql & " AND IsNull(M_仕入先営業所設定.営業所CD,0)=" & pEigyo
	end if
	if pPtn<>"" then
		xSql = xSql & " AND IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)=" & pKbn
		xSql = xSql & " AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)=" & pPtn
	end if
	xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
	xSql = xSql & "         ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "         ,IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6)"
	xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7)"
	xSql = xSql & "         ,IsNull(M_仕入先営業所設定.営業所CD,0),M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位"
	xSql = xSql & " ORDER BY M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "	        ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) DESC"

	xResult = cfMkArraySearchData(xSql,xTemp,rHaisoInfo,false)
	cfGetShiireHaisoInfo = xResult

end function

function cfGetShiireSpecial(pKigyo,pTenpo,pShiire,pEigyo,pNohinDay,pPtn,pKbn)
'************************************************************************
'*  関数名　　: cfGetShiireSpecial() 
'*  版数　　　: 001
'*  機能概要　: 仕入先の特殊配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pShiire:仕入先CD, pEigyo:営業所CD, pNohinDay:納品日, pPtn:配送ﾊﾟﾀｰﾝCD, pKbn:当日納品区分
'*  戻り値　　: ｴﾗｰ発生時:False, 成功時:発注日(休日設定時は"0000/00/00"を返す)
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xHacchuDay		'発注日
Dim xCnt
Dim xSpecial()
Dim xSpecialTmp()

	cfGetShiireSpecial=false
	
	'休日ﾃﾞｰﾀを取得
	xSql = "SELECT 休日区分,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ"
	xSql = xSql & " WHERE 仕入先CD = " & pShiire
	xSql = xSql & "   AND 日付 = '" & pNohinDay & "'"
	xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
	xSql = xSql & "   AND (営業所CD = " & pEigyo & " OR 営業所CD = 0)"
	xSql = xSql & "   AND (店舗CD = " & pTenpo & " OR 店舗CD = 0)"
	xSql = xSql & "   AND (企業CD = " & pKigyo & " OR 企業CD = 0)"
	if pKbn="1" then
		xSql = xSql & " AND 休日区分=0"
	end if
	xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"
	select case cfMkArraySearchData(xSql,xCnt,xSpecial,false)
	case SQL_SUCCESS
		if cstr(xSpecial(0,0)) ="0" then 
			xHacchuDay="0000/00/00"
		else
			if pKbn="0" then
				xHacchuDay=xSpecial(2,0)
			end if
		end if
		if pKbn="1" and cint(xCnt)>1 then
			if clng(xSpecial(3,0))=clng(xSpecial(3,1)) _
			   and clng(xSpecial(4,0))=clng(xSpecial(4,1)) _
			   and clng(xSpecial(5,0))=clng(xSpecial(5,1)) _
			   and ccur(xSpecial(6,0))=ccur(xSpecial(6,1)) _
			   and clng(xSpecial(0,0))=0 then
			   xHacchuDay="0000/00/00"
			end if
		end if
	case SQL_NG
	'エラー
		exit function
	end select
	
	cfGetShiireSpecial=xHacchuDay
	exit function
	
end function

function cfGetShiireShime(pKigyo,pTenpo,pShiire,pEigyo,pHacchuDay,pKbn,pPtn,rTime)
'************************************************************************
'*  関数名　　: cfGetShiireShime
'*  版数　　　: 001
'*  機能概要　: 発注締時間取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp			'Temp
Dim xAryTemp()		'Temp
	
	cfGetShiireShime = false
		
	'締時間の取得
	xStr = "SELECT 発注締時間 "
	xStr = xStr & " FROM M_発注締時間 "
	xStr = xStr & " WHERE (企業CD = " & pKigyo & " or 企業CD = 0)"
	xStr = xStr & " AND (発注曜日 = " & WeekDay(pHacchuDay) & " OR 発注日 = '" & pHacchuDay & "') "
	xStr = xStr & " AND (店舗CD = " & pTenpo & " OR 店舗CD = 0) "
	xStr = xStr & " AND (営業所CD = " & pEigyo & " OR 営業所CD = 0) "
	xStr = xStr & " AND 仕入先CD = " & pShiire
	xStr = xStr & " AND 当日納品区分 = " & pKbn
	xStr = xStr & " AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
	xStr = xStr & " ORDER BY 発注日,店舗CD DESC,営業所CD DESC,企業CD DESC"
	
	select case cfMkArraySearchData(xStr,xTemp,xAryTemp,false)
	case SQL_SUCCESS
		rTime = xAryTemp(0,0)
	case SQL_DATA_NONE
		if cint(pKbn) = 0 then
			xStr = "SELECT 発注締時間 FROM M_企業仕入先 WHERE 企業CD = " & pKigyo & " AND 仕入先CD = " & pShiire
			select case cfMkArraySearchData(xStr,xTemp,xAryTemp,false)
			case SQL_SUCCESS
				rTime = xAryTemp(0,0)
			case else
			'エラー
				exit function
			end select
		else
			rTime = ""
		end if
	case SQL_NG
	'エラー
		exit function
	end select

	cfGetShiireShime = true
	
end function

function cfGetShiireHattyuDay(pKigyo,pTenpo,pShiire,pEigyo,pNohinday,pKbn,pPtn,rLastHacchuDay)
'************************************************************************
'*  関数名　　: cfGetShiireHattyuDay
'*  版数　　　: 001
'*  機能概要　: 納品日から最終発注日(+締時間)の取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Rev 5.2.28 初版  by 山村
'************************************************************************
'一時変数（Temp)
Dim xTmpHaiso()
Dim xResult
Dim xWeekDay
Dim xGetWeekDay
Dim xTmpNohinDay
Dim xTmpHacchuDay
Dim xSpan
Dim xShime

on error resume next
	
	cfGetShiireHattyuDay = false

	xWeekDay=Weekday(pNohinday)	'納品曜日取得
	
	'特殊設定の取得
	xTmpHacchuDay=cfGetShiireSpecial(pKigyo,pTenpo,pShiire,pEigyo,pNohinday,pPtn,pKbn)
	select case xTmpHacchuDay
	case ""
		'特殊ｶﾚﾝﾀﾞ無し
		xResult=cfGetShiireHaisoInfo(pKigyo,pTenpo,xTmpHaiso,pShiire,pEigyo,pKbn,pPtn)
		select case xResult
		case SQL_DATA_NONE
			xShime = "99:99"
			cfGetShiireHattyuDay = true
			exit function
		case SQL_NG
			agintError = 99
			exit function
		end select
		
		if isNull(xTmpHaiso(cint(xWeekDay)+3,0)) then
			xGetWeekDay=xWeekDay-1
			if cint(xGetWeekDay)<1 then
				xGetWeekDay=7
			end if
		else
			xGetWeekDay=xTmpHaiso(cint(xWeekDay)+3,0)
		end if
	
		if pKbn="1" then
		'当日納品
			if cint(xGetWeekDay)<>cint(xWeekDay) then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				cfGetShiireHattyuDay = true
				exit function
			else
				xTmpHacchuDay=pNohinday
				xTmpNohinDay=pNohinday
			end if
		else
		'通常納品
			if cint(xGetWeekDay)=0 then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				cfGetShiireHattyuDay = true
				exit function
			else
				Do until cint(xGetWeekDay)<cint(xWeekDay)
					xWeekDay=xWeekDay+7
				loop
				xSpan=cint(xWeekDay)-cint(xGetWeekDay)
				xTmpHacchuDay=Format(DateAdd("d",-xSpan,pNohinday),"yyyy/mm/dd")
			end if
		end if
	case false
		'ｴﾗｰ
		exit function
	case "0000/00/00"
		'ﾏｽﾀが変更されている
		xShime = "99:99"
		cfGetShiireHattyuDay = true
		exit function
	case else
		'特殊ｶﾚﾝﾀﾞ設定有り
	end select
	
	xShime = ""
	
	If cfGetShiireShime(pKigyo,pTenpo,pShiire,pEigyo,xTmpHacchuDay,pKbn,pPtn,xShime) = False Then
	    Exit Function
	end if
	
	if cstr(xShime)<>"" then
		if cstr(agstrKirikaeTime) >= cstr(xShime) then
			rLastHacchuDay = format(dateadd("d",1,xTmpHacchuDay),"yyyy/mm/dd") & " " & xShime 
		else
			rLastHacchuDay = xTmpHacchuDay & " " & xShime 
		end if
	else
		'ﾏｽﾀが変更されている
		xShime = "99:99"
	end if
							
	cfGetShiireHattyuDay = true
			
end function

Function cfGetSql_ShiiresakiSelectBox_Of_SearchCondition(ByVal vKigyoCd,ByVal vTenpoCd,ByVal vBaseDay,ByVal vYusenJunniFlg)
'************************************************************************
'*  関数名　　: cfGetSql_ShiiresakiSelectBox_Of_SearchCondition
'*  機能概要　: 検索条件の仕入先セレクトボックス用SQL文生成
'*  引数　　　: vKigyoCd      ：企業コード
'*            : vTenpoCd      ：店舗コード
'*            : vBaseDay      ：基点日(取引終了日を見ない時は""を渡す)
'*            : vYusenJunniFlg：優先順位フラグ(selectboxのvalueに優先順位を含める場合、True)
'*  戻り値　　: SQL文
'*  備考　　　: ghf110\common\vbscript_kensaku.asp内のafGetShiiresakiを移植し、
'*            : VM_店舗使用食材の中身を仕入先取得に必要な列のみに絞込み
'*  更新履歴　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Dim xSql

	'M_企業仕入先から仕入先取得
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先略称"
    If vYusenJunniFlg = True Then
	    xSql = xSql & "     , (RIGHT('000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,M_店舗仕入先選択.仕入先CD),8))"
	Else
	    xSql = xSql & "     , CONVERT(VARCHAR,M_店舗仕入先選択.仕入先CD)"
    End If
    xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "     , M_店舗仕入先選択.優先順位"
	xSql = xSql & "     , 1 "
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & vKigyoCd
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & vTenpoCd
	If vBaseDay <> "" Then
	    xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= '" & vBaseDay & "'"
	End If
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '(配送)' + M_店舗.店舗名称"
	xSql = xSql & "     , 'h' + convert(varchar,M_店舗.店舗CD)"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 2"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_店舗 "
	xSql = xSql & "         WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "           AND 店舗CD <> " & vTenpoCd
	xSql = xSql & "           AND 店舗区分 = 2 "
	xSql = xSql & "       ) AS M_店舗 "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_配送店舗設定"
	xSql = xSql & "         WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "           AND 店舗CD = " & vTenpoCd
	xSql = xSql & "       ) M_配送店舗設定"
	xSql = xSql & "    ON M_店舗.企業CD = M_配送店舗設定.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD=M_配送店舗設定.配送部門CD"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '(配送)'+WK_配送.店舗名称"
	xSql = xSql & "     , 'h' + convert(varchar,VM_店舗.配送部門CD)"
	xSql = xSql & "     , VM_店舗.配送部門CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 2"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 配送部門CD"
'	xSql = xSql & "          FROM VM_店舗使用食材"
	xSql = xSql & "          FROM ("
    xSql = xSql & "                 SELECT"
    xSql = xSql & "                     VM_企業店舗食材WK.企業CD"
    xSql = xSql & "                     , VM_企業店舗食材WK.店舗CD"
    xSql = xSql & "                     , CASE "
    xSql = xSql & "                         WHEN VM_企業店舗食材WK.配送部門CD = VM_企業店舗食材WK.店舗CD "
    xSql = xSql & "                         THEN 0 "
    xSql = xSql & "                         ELSE VM_企業店舗食材WK.配送部門CD "
    xSql = xSql & "                         END AS 配送部門CD "
    xSql = xSql & "                 FROM"
    xSql = xSql & "                     ( "
    xSql = xSql & "                         SELECT"
    xSql = xSql & "                             M_店舗.企業CD"
    xSql = xSql & "                             , M_店舗.店舗CD"
    xSql = xSql & "                             , M_店舗.業態CD"
    xSql = xSql & "                             , M_企業食材.企業食材CD"
    xSql = xSql & "                             , M_企業食材.半製品区分"
    xSql = xSql & "                             , ISNULL( "
    xSql = xSql & "                                 M_食材店舗単価.旧食材ID"
    xSql = xSql & "                                 , ISNULL(M_食材地区単価.旧食材ID, M_企業食材.旧食材ID)"
    xSql = xSql & "                             ) AS 旧食材ID"
    xSql = xSql & "                             , ISNULL( "
    xSql = xSql & "                                 M_食材店舗単価.新食材ID"
    xSql = xSql & "                                 , ISNULL(M_食材地区単価.新食材ID, M_企業食材.新食材ID)"
    xSql = xSql & "                             ) AS 新食材ID"
    xSql = xSql & "                             , CASE "
    xSql = xSql & "                                 WHEN M_企業食材.配送区分 = 1 "
    xSql = xSql & "                                 THEN ISNULL(M_配送店舗設定.配送部門CD, 0) "
    xSql = xSql & "                                 ELSE M_企業食材.配送部門CD "
    xSql = xSql & "                                 END 配送部門CD "
    xSql = xSql & "                         FROM"
    xSql = xSql & "                             M_企業 "
    xSql = xSql & "                             INNER JOIN M_店舗 "
    xSql = xSql & "                                 ON M_企業.企業CD = M_店舗.企業CD "
    xSql = xSql & "                             LEFT JOIN M_配送店舗設定 "
    xSql = xSql & "                                 ON M_企業.企業CD = M_配送店舗設定.企業CD "
    xSql = xSql & "                                 AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
    xSql = xSql & "                             INNER JOIN M_企業食材 "
    xSql = xSql & "                                 ON M_企業.企業CD = M_企業食材.企業CD "
    xSql = xSql & "                             LEFT JOIN M_食材地区単価 "
    xSql = xSql & "                                 ON M_企業.企業CD = M_食材地区単価.企業CD "
    xSql = xSql & "                                 AND M_店舗.地区CD = M_食材地区単価.地区CD "
    xSql = xSql & "                                 AND M_企業食材.企業食材CD = M_食材地区単価.企業食材CD "
    xSql = xSql & "                             LEFT JOIN M_食材店舗単価 "
    xSql = xSql & "                                 ON M_企業.企業CD = M_食材店舗単価.企業CD "
    xSql = xSql & "                                 AND M_店舗.店舗CD = M_食材店舗単価.店舗CD "
    xSql = xSql & "                                 AND M_企業食材.企業食材CD = M_食材店舗単価.企業食材CD"
    xSql = xSql & "                     ) AS VM_企業店舗食材WK "
    xSql = xSql & "                     LEFT JOIN ( "
    xSql = xSql & "                         SELECT"
    xSql = xSql & "                             M_業者企業食材.*"
    xSql = xSql & "                             , M_店舗仕入先選択.店舗CD "
    xSql = xSql & "                         FROM"
    xSql = xSql & "                             M_業者企業食材 "
    xSql = xSql & "                             INNER JOIN M_店舗仕入先選択 "
    xSql = xSql & "                                 ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "                                 AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD"
    xSql = xSql & "                     ) M_業者企業食材 "
    xSql = xSql & "                         ON VM_企業店舗食材WK.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.旧食材ID = M_業者企業食材.食材ID "
    xSql = xSql & "                         AND CASE "
    xSql = xSql & "                             WHEN VM_企業店舗食材WK.配送部門CD <> 0 "
    xSql = xSql & "                             THEN VM_企業店舗食材WK.配送部門CD "
    xSql = xSql & "                             ELSE VM_企業店舗食材WK.店舗CD "
    xSql = xSql & "                             END = M_業者企業食材.店舗CD "
    xSql = xSql & "                     LEFT JOIN ( "
    xSql = xSql & "                         SELECT"
    xSql = xSql & "                             M_業者企業食材.*"
    xSql = xSql & "                             , M_店舗仕入先選択.店舗CD "
    xSql = xSql & "                         FROM"
    xSql = xSql & "                             M_業者企業食材 "
    xSql = xSql & "                             INNER JOIN M_店舗仕入先選択 "
    xSql = xSql & "                                 ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & "                                 AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD"
    xSql = xSql & "                     ) 新M_業者企業食材 "
    xSql = xSql & "                         ON VM_企業店舗食材WK.企業CD = 新M_業者企業食材.企業CD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.新食材ID = 新M_業者企業食材.食材ID "
    xSql = xSql & "                         AND CASE "
    xSql = xSql & "                             WHEN VM_企業店舗食材WK.配送部門CD <> 0 "
    xSql = xSql & "                             THEN VM_企業店舗食材WK.配送部門CD "
    xSql = xSql & "                             ELSE VM_企業店舗食材WK.店舗CD "
    xSql = xSql & "                             END = 新M_業者企業食材.店舗CD "
    xSql = xSql & "                         AND ISNULL(VM_企業店舗食材WK.新食材ID, 0) <> 0 "
    xSql = xSql & "                     LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 0) WK_業態食材 "
    xSql = xSql & "                         ON VM_企業店舗食材WK.企業CD = WK_業態食材.企業CD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.業態CD = WK_業態食材.KEYCD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.企業食材CD = WK_業態食材.企業食材CD "
    xSql = xSql & "                     LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 1) WK_店舗食材 "
    xSql = xSql & "                         ON VM_企業店舗食材WK.企業CD = WK_店舗食材.企業CD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.店舗CD = WK_店舗食材.KEYCD "
    xSql = xSql & "                         AND VM_企業店舗食材WK.企業食材CD = WK_店舗食材.企業食材CD "
    xSql = xSql & "                 WHERE"
    xSql = xSql & "                     ( "
    xSql = xSql & "                         ( "
    xSql = xSql & "                             VM_企業店舗食材WK.半製品区分 = 0 "
    xSql = xSql & "                             AND NOT ( "
    xSql = xSql & "                                 M_業者企業食材.業者CD IS NULL "
    xSql = xSql & "                                 AND 新M_業者企業食材.業者CD IS NULL"
    xSql = xSql & "                             )"
    xSql = xSql & "                         ) "
    xSql = xSql & "                         OR VM_企業店舗食材WK.半製品区分 = 1"
    xSql = xSql & "                     ) "
    xSql = xSql & "                     AND WK_業態食材.企業食材CD IS NULL "
    xSql = xSql & "                     AND WK_店舗食材.企業食材CD IS NULL"
	xSql = xSql & "               ) VM_店舗使用食材"
	xSql = xSql & "         WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "           AND 配送部門CD <> 0"
	xSql = xSql & "           AND 店舗CD = " & vTenpoCd 
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD,店舗CD,配送部門CD"
	xSql = xSql & "       ) VM_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "           AND 店舗区分 = 2"
	xSql = xSql & "       ) WK_配送"
	xSql = xSql & "    ON VM_店舗.企業CD = WK_配送.企業CD"
	xSql = xSql & "   AND VM_店舗.配送部門CD = WK_配送.店舗CD"
	xSql = xSql & " WHERE VM_店舗.配送部門CD <> VM_店舗.店舗CD"
	xSql = xSql & "   AND IsNull(WK_配送.企業CD, 0) <> 0"
	xSql = xSql & " ORDER BY 5,4,3"

    cfGetSql_ShiiresakiSelectBox_Of_SearchCondition = xSql
End Function

'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★　配送部門情報取得　★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★


function cfGetCenterHaisoInfo(pKigyo,pTenpo,pChiku,rHaisoInfo,pHaisoCd,pKbn,pPtn)
'************************************************************************
'*  関数名　　: cfGetCenterHaisoInfo() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pChiku:地区CD, pHaisoCd:配送部門CD, pKbn:当日納品区分, pPtn:配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: rHaisoInfo:配送ﾊﾟﾀｰﾝ, 成功時:SQL_SUCCESS, 失敗時:SQL_NG, ﾃﾞｰﾀ無:SQL_DATA_NONE
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xResult			'検索結果
Dim xTemp			'Temp

	erase rHaisoInfo
	'店舗-配送設定されている配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝ取得
	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xSql = xSql & ",IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_地区配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日1,TBL_地区配送.納品日1),TBL_企業配送.納品日1),0) 納品日1"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日2,TBL_地区配送.納品日2),TBL_企業配送.納品日2),0) 納品日2"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日3,TBL_地区配送.納品日3),TBL_企業配送.納品日3),0) 納品日3"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日4,TBL_地区配送.納品日4),TBL_企業配送.納品日4),0) 納品日4"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日5,TBL_地区配送.納品日5),TBL_企業配送.納品日5),0) 納品日5"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日6,TBL_地区配送.納品日6),TBL_企業配送.納品日6),0) 納品日6"
	xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日7,TBL_地区配送.納品日7),TBL_企業配送.納品日7),0) 納品日7"
	xSql = xSql & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称,'') 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,配送部門CD FROM M_配送店舗設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
	if pHaisoCd<>"" then
		xSql = xSql & " AND 配送部門CD=" & pHaisoCd 
	end if
	xSql = xSql & "       UNION SELECT 企業CD,店舗CD,配送部門CD FROM VM_企業店舗食材 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
	if pHaisoCd<>"" then
		xSql = xSql & " AND 配送部門CD=" & pHaisoCd 
	else
		xSql = xSql & " AND 配送部門CD<>0"
	end if
	xSql = xSql & ") M_配送店舗設定"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "        ON M_配送店舗設定.企業CD=M_店舗.企業CD"
	xSql = xSql & "       AND M_配送店舗設定.配送部門CD=M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 地区CD=0 AND 店舗CD=0"
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & "            UNION SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 地区CD=" & pChiku 
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & "            UNION SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & ") TBL_配送"
	xSql = xSql & "        ON M_店舗.企業CD=TBL_配送.企業CD"
	xSql = xSql & "       AND M_店舗.店舗CD=TBL_配送.配送部門CD"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 地区CD=0 AND 店舗CD=0"
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & ") TBL_企業配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
	xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_企業配送.配送部門CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_企業配送.当日納品区分"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 地区CD=" & pChiku
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & ") TBL_地区配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_地区配送.企業CD"
	xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_地区配送.配送部門CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_地区配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_地区配送.当日納品区分"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	if pKbn<>"" then
		xSql = xSql & " AND 当日納品区分=" & pKbn
	end if
	xSql = xSql & ") TBL_店舗配送"
	xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
	xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_店舗配送.配送部門CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_店舗配送.当日納品区分"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & pKigyo 
	xSql = xSql & ") M_配送ﾊﾟﾀｰﾝ"
	xSql = xSql & "        ON TBL_配送.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & "       AND TBL_配送.配送部門CD=M_配送ﾊﾟﾀｰﾝ.配送部門CD"
	xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " WHERE M_配送店舗設定.企業CD = " & pKigyo 
	xSql = xSql & "   AND M_配送店舗設定.店舗CD = " & pTenpo 
	if pPtn<>"" then
		xSql = xSql & " AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)=" & pPtn
	end if
	xSql = xSql & " ORDER BY M_配送店舗設定.店舗CD"
	xSql = xSql & ",IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)"
	xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_地区配送.当日納品区分),TBL_企業配送.当日納品区分) DESC"

	xResult = cfMkArraySearchData(xSql,xTemp,rHaisoInfo,false)
	cfGetCenterHaisoInfo = xResult

end function

function cfGetHaisoSpecial(pKigyo,pTenpo,pHaiso,pChiku,pNohinDay,pPtn)
'************************************************************************
'*  関数名　　: cfGetHaisoSpecial() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の特殊配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pHaiso:配送部門CD, pChiku:地区CD, pNohinDay:納品日, pPtn:配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: ｴﾗｰ発生時:False, 成功時:発注日(休日設定時は"0000/00/00"を返す)
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xHacchuDay		'発注日
Dim xTemp			'Temp
Dim xSpecial()		'ｶﾚﾝﾀﾞ取得配列

	cfGetHaisoSpecial=false
	
	'休日ﾃﾞｰﾀを取得
	xSql = "SELECT 納品日,発注日 FROM M_配送ｶﾚﾝﾀﾞ"
	xSql = xSql & " WHERE 企業CD = " & pKigyo
	xSql = xSql & "   AND 配送部門CD = " & pHaiso
	xSql = xSql & "   AND 納品日 = '" & pNohinDay & "'"
	xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
	xSql = xSql & "   AND (地区CD = " & pChiku & " OR 地区CD = 0)"
	xSql = xSql & "   AND (店舗CD = " & pTenpo & " OR 店舗CD = 0)"
	xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"
	select case cfMkArraySearchData(xSql,xTemp,xSpecial,false)
	case SQL_SUCCESS
		if cstr(xSpecial(1,0)) ="" then 
			xHacchuDay="0000/00/00"
		else
			xHacchuDay=xSpecial(1,0)
		end if
	case SQL_NG
	'エラー
		exit function
	end select
		
	cfGetHaisoSpecial=xHacchuDay
	
end function

function cfGetHaisoShime(pKigyo,pTenpo,pChiku,pHaiso,pHacchuDay,pKbn,pPtn,rTime)
'************************************************************************
'*  関数名　　: cfGetShiireShime
'*  版数　　　: 001
'*  機能概要　: 発注締時間取得(配送部門)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
Dim xAryTemp()
	
	cfGetHaisoShime = false
		
	'締時間の取得
	xStr = "SELECT 発注締時間 "
	xStr = xStr & " FROM M_発注締時間配送 "
	xStr = xStr & " WHERE (企業CD = " & pKigyo & " or 企業CD = 0)"
	xStr = xStr & " AND (発注曜日 = " & WeekDay(pHacchuDay) & " OR 発注日 = '" & pHacchuDay & "') "
	xStr = xStr & " AND (店舗CD = " & pTenpo & " OR 店舗CD = 0) "
	xStr = xStr & " AND (地区CD = " & pChiku & " OR 地区CD = 0) "
	xStr = xStr & " AND 配送部門CD = " & pHaiso
	xStr = xStr & " AND 当日納品区分 = " & pKbn
	xStr = xStr & " AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
	xStr = xStr & " ORDER BY 発注日,店舗CD DESC,地区CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD"
	
	select case cfMkArraySearchData(xStr,xTemp,xAryTemp,false)
	case SQL_SUCCESS
		rTime = xAryTemp(0,0)
	case SQL_DATA_NONE
		rTime = ""
	case SQL_NG
	'エラー
		exit function
	end select

	cfGetHaisoShime = true
	
end function

function cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,pHaiso,pNohinday,pKbn,pPtn,rLastHacchuDay)
'************************************************************************
'*  関数名　　: cfGetHaisoHattyuDay
'*  版数　　　: 001
'*  機能概要　: 納品日から最終発注日(+締時間)の取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Rev 5.2.28 初版  by 山村
'************************************************************************
'一時変数（Temp)
Dim xTmpHaiso()
Dim xResult
Dim xWeekDay
Dim xGetWeekDay
Dim xTmpNohinDay
Dim xTmpHacchuDay
Dim xSpan
Dim xShime

on error resume next
	
	cfGetHaisoHattyuDay = false

	xWeekDay=Weekday(pNohinday)	'納品曜日取得
	xTmpHacchuDay=""
	'特殊設定の取得
	xTmpHacchuDay=cfGetHaisoSpecial(pKigyo,pTenpo,pHaiso,pChiku,pNohinday,pPtn)
	select case xTmpHacchuDay
	case ""
		'特殊ｶﾚﾝﾀﾞ無し
		xResult=cfGetCenterHaisoInfo(pKigyo,pTenpo,pChiku,xTmpHaiso,pHaiso,pKbn,pPtn)
		select case xResult
		case SQL_DATA_NONE
			xShime = "99:99"
			cfGetHaisoHattyuDay = true
			exit function
		case SQL_NG
			agintError = 99
			exit function
		end select
		
		if isNull(xTmpHaiso(cint(xWeekDay)+3,0)) then
			xGetWeekDay=xWeekDay-1
			if cint(xGetWeekDay)<1 then
				xGetWeekDay=7
			end if
		else
			xGetWeekDay=xTmpHaiso(cint(xWeekDay)+3,0)
		end if
	
		if pKbn="1" then
		'当日納品
			if cint(xGetWeekDay)<>cint(xWeekDay) then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				cfGetHaisoHattyuDay = true
				exit function
			else
				xTmpHacchuDay=pNohinday
				xTmpNohinDay=pNohinday
			end if
		else
		'通常納品
			if cint(xGetWeekDay)=0 then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				cfGetHaisoHattyuDay = true
				exit function
			else
				Do until cint(xGetWeekDay)<=cint(xWeekDay)
					xWeekDay=xWeekDay+7
				loop
				xSpan=cint(xWeekDay)-cint(xGetWeekDay)
				xTmpHacchuDay=Format(DateAdd("d",-xSpan,pNohinday),"yyyy/mm/dd")
			end if
		end if
	case false
		'ｴﾗｰ
		exit function
	case "0000/00/00"
		'ﾏｽﾀが変更されている
		xShime = "99:99"
		cfGetHaisoHattyuDay = true
		exit function
	case else
		'特殊ｶﾚﾝﾀﾞ設定有り
	end select
	
	xShime = ""
	
	If cfGetHaisoShime(pKigyo,pTenpo,pChiku,pHaiso,xTmpHacchuDay,pKbn,pPtn,xShime) = False Then
	    Exit Function
	end if
	
	if cstr(xShime)<>"" then
		if cstr(agstrKirikaeTime) >= cstr(xShime) then
			rLastHacchuDay = format(dateadd("d",1,xTmpHacchuDay),"yyyy/mm/dd") & " " & xShime 
		else
			rLastHacchuDay = xTmpHacchuDay & " " & xShime 
		end if
	else
		'ﾏｽﾀが変更されている
		xShime = "99:99"
	end if
							
	cfGetHaisoHattyuDay = true
			
end function




'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★　納品日取得関連　★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★


function afGetNearDayHaiso(pWkSession,pWkTime,pKigyo,pTenpo,pBumon,pChiku,pShiire,pHaisoKbn,pSDate)
'************************************************************************
'*  関数名　　: afGetNearDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 直近納品日の取得
'*  引数　　　: pWkSession : SESSIONID
'*　　　　　　: pWkTime    : WK作成日付
'*　　　　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pBumon	  : 部門CD
'*　　　　　　: pChiku	  : 地区CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pHaisoKbn  : 配送区分(配送部門指定時のみ1)
'*　　　　　　: pSDate	  : 発注日(納品ﾁｪｯｸ開始日)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/10/04 Ver 002 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'*  更新履歴　: 2006/03/24 Ver 003 締時間比較部バグ修正 (00:00～04:00の期間締時間後も入力ができてしまう)  by 山村
'************************************************************************
Dim xTemp
'Index
Dim xCnt				'ﾊﾟﾀｰﾝ件数
Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop			'加算日

'変数
Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

on error resume next
	
	afGetNearDayHaiso = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "1" then
	'配送部門(配送ﾊﾟﾀｰﾝ取得)
		xStr = "SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),店舗名称 FROM"
		xStr = xStr & " (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_店舗.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_店舗.店舗CD"
		xStr = xStr & " WHERE M_配送ﾊﾟﾀｰﾝ.企業CD=" & pKigyo
		if pShiire<>"0" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & pShiire
		end if
		xStr = xStr & " UNION"
		xStr = xStr & " SELECT M_店舗.店舗CD 配送部門CD,M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_店舗"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & " WHERE M_店舗.企業CD=" & pKigyo
			xStr = xStr & " AND M_店舗.店舗区分=2" 
		if pShiire<>"0" then
			xStr = xStr & " AND M_店舗.店舗CD=" & pShiire 
		end if
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
		xStr = xStr & " ORDER BY 1,2"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				'４週間先までﾁｪｯｸ
				for xDayLoop=0 to 28
					'納品日取得
					xWkNohinDay=Format(DateAdd("d",xDayLoop,pSDate),"yyyy/mm/dd")
					xChkTime=""
					xNohinKbn=xHaisoPtn(3,xRowPtn)
					'配送可能かﾁｪｯｸ(引数)
					if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
					if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
						xNohinKbn=0
						if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
							agintError = 99
							exit function
						end if
					end if

					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime _
						and (xChkTime>agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
						  or (xChkTime>Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") and agstrKirikaeTime >= right(xChkTime,5)) then
					'締時間ﾁｪｯｸ
						ReDim Preserve agstrNouhinTbl(8, xCnt)
						agstrNouhinTbl(0, xCnt) = 999999999							'仕入先CD
						agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
						agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
						agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
						agstrNouhinTbl(4, xCnt) = 0									'営業所CD
						agstrNouhinTbl(5, xCnt) = ""								'締時間
						agstrNouhinTbl(6, xCnt) = xHaisoPtn(0,xRowPtn)				'配送部門CD
						agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
						agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
						xCnt = xCnt + 1
						exit for
					end if
				next
			next
		end select
	end if
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "0" then
	'仕入先
		xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),仕入先略称,営業所CD"
		xStr = xStr & " FROM (SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xStr = xStr & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_店舗仕入先選択"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & pKigyo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_企業仕入先"
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xStr = xStr & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
'		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr & "            FROM ("
		xStr = xStr & "            SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
		xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
		xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
		xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "  FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & " UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
'		xStr = xStr & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_企業配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_営業所配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
		xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") TBL_店舗配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
		xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
		xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				'４週間先までﾁｪｯｸ
				for xDayLoop=0 to 28
					'納品日取得
					xWkNohinDay=Format(DateAdd("d",xDayLoop,pSDate),"yyyy/mm/dd")
					xChkTime=""
					'配送可能かﾁｪｯｸ(引数)
					xNohinKbn=xHaisoPtn(3,xRowPtn)
					if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
					if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
						xNohinKbn=0
						if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
							agintError = 99
							exit function
						end if
					end if
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime _
						and ((xChkTime>agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
						      or (xChkTime>Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") _
						      and agstrKirikaeTime >= right(xChkTime,5))) then
					'締時間ﾁｪｯｸ
						ReDim Preserve agstrNouhinTbl(8, xCnt)
						agstrNouhinTbl(0, xCnt) = xHaisoPtn(0,xRowPtn)				'仕入先CD
						agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
						agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
						agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
						agstrNouhinTbl(4, xCnt) = xHaisoPtn(5,xRowPtn)				'営業所CD
						agstrNouhinTbl(5, xCnt) = ""								'締時間
						agstrNouhinTbl(6, xCnt) = 0									'配送部門CD
						agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
						agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
						xCnt = xCnt + 1
						exit for
					end if
				next
			next
		end select
	end if	
	
	if clng(xCnt)>0 then
		'WK作成
		if not(afInsToWk(pWkTime,pWkSession,pBumon)) then exit function
	end if
	afGetNearDayHaiso = true
		
End function

function afChkDayHaiso(pWkSession,pWkTime,pKigyo,pTenpo,pBumon,pChiku,pShiire,pHaisoKbn,pSDate,pKbn,pPtn)
'************************************************************************
'*  関数名　　: afChkDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 指定納品日の配送ﾁｪｯｸ
'*  引数　　　: pWkSession : SESSIONID
'*　　　　　　: pWkTime    : WK作成日付
'*　　　　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pBumon	  : 部門CD
'*　　　　　　: pChiku	  : 地区CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pHaisoKbn  : 配送区分(配送部門指定時のみ1)
'*　　　　　　: pSDate	  : 指定納品日
'*　　　　　　: pKbn		  : 当日納品区分
'*　　　　　　: pPtn		  : 配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/10/04 Ver 002 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'*  更新履歴  : 2009/02/04 Rev 9.2.4 携帯発注対応  by 大庭
'************************************************************************
Dim xTemp
'Index
Dim xCnt				'ﾊﾟﾀｰﾝ件数
Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop			'加算日

'変数
Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

on error resume next
	
	afChkDayHaiso = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "1" then
	'配送部門(配送ﾊﾟﾀｰﾝ取得)
		xStr = "SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),店舗名称 FROM"
		xStr = xStr & " (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_店舗.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_店舗.店舗CD"
		xStr = xStr & " WHERE M_配送ﾊﾟﾀｰﾝ.企業CD=" & pKigyo
		if pShiire<>"0" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & pShiire
		end if
		if pKbn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & " UNION"
		xStr = xStr & " SELECT M_店舗.店舗CD 配送部門CD,M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_店舗"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & " WHERE M_店舗.企業CD=" & pKigyo
			xStr = xStr & " AND M_店舗.店舗区分=2" 
		if pShiire<>"0" then
			xStr = xStr & " AND M_店舗.店舗CD=" & pShiire 
		end if
		if pKbn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
		xStr = xStr & " ORDER BY 1,2"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xWkNohinDay=pSDate
				xChkTime=""
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				'配送可能かﾁｪｯｸ(引数)
				if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					agintError = 99
					exit function
				end if
				if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
					xNohinKbn=0
					if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
				end if

				if (xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime) or trim(agintNGFoodDispFlg)="1"  then
				'締時間ﾁｪｯｸ
					ReDim Preserve agstrNouhinTbl(9, xCnt)	
					agstrNouhinTbl(0, xCnt) = 999999999							'仕入先CD
					agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
					agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
					agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
					agstrNouhinTbl(4, xCnt) = 0									'営業所CD
					agstrNouhinTbl(5, xCnt) = ""								'締時間
					agstrNouhinTbl(6, xCnt) = xHaisoPtn(0,xRowPtn)				'配送部門CD
					agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
					agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime then
						agstrNouhinTbl(9, xCnt) = 0
					else
						agstrNouhinTbl(9, xCnt) = 1
					end if					
					xCnt = xCnt + 1
					exit for
				end if
			next
		end select
	end if
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "0" then
	'仕入先
		xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),仕入先略称,営業所CD"
		xStr = xStr & " FROM (SELECT M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xStr = xStr & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_店舗仕入先選択"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & pKigyo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_企業仕入先"
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xStr = xStr & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
'		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr & "            FROM ("
		xStr = xStr & "            SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
		xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
		xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
		xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & " LEFT JOIN "
'		xStr = xStr & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "  FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & " UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & ") TBL_企業配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_営業所配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
		xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") TBL_店舗配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
		xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " WHERE 企業CD = " & pKigyo 
		if pKbn<>"" then
			xStr = xStr & " AND 当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND 配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
		xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xWkNohinDay=pSDate
				xChkTime=""
				'配送可能かﾁｪｯｸ(引数)
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					agintError = 99
					exit function
				end if
				if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
					xNohinKbn=0
					if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
				end if
				if (xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime) or trim(agintNGFoodDispFlg)="1" then
				'締時間ﾁｪｯｸ
					ReDim Preserve agstrNouhinTbl(9, xCnt)
					agstrNouhinTbl(0, xCnt) = xHaisoPtn(0,xRowPtn)				'仕入先CD
					agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
					agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
					agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
					agstrNouhinTbl(4, xCnt) = xHaisoPtn(5,xRowPtn)				'営業所CD
					agstrNouhinTbl(5, xCnt) = ""								'締時間
					agstrNouhinTbl(6, xCnt) = 0									'配送部門CD
					agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
					agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime then
						agstrNouhinTbl(9, xCnt) = 0
					else
						agstrNouhinTbl(9, xCnt) = 1
					end if
					xCnt = xCnt + 1
				end if
			next
		end select
	end if	
	
	if clng(xCnt)>0 then
		'WK作成(haisocommon.aspの関数呼出)
		If Not afInsToWk(pWkTime,pWkSession,pBumon) Then
			Exit Function
		End If
	end if
	
	afChkDayHaiso = true
		
End function

function afChkDayHaiso_ZenBumon(pWkSession,pWkTime,pKigyo,pTenpo,pBumon,pChiku,pShiire,pHaisoKbn,pSDate,pKbn,pPtn)
'************************************************************************
'*  関数名　　: afChkDayHaiso_ZenBumon() 
'*  機能概要　: 指定納品日の配送ﾁｪｯｸ
'*  引数　　　: pWkSession : SESSIONID
'*　　　　　　: pWkTime    : WK作成日付
'*　　　　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pBumon	  : 部門CD
'*　　　　　　: pChiku	  : 地区CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pHaisoKbn  : 配送区分(配送部門指定時のみ1)
'*　　　　　　: pSDate	  : 指定納品日
'*　　　　　　: pKbn		  : 当日納品区分
'*　　　　　　: pPtn		  : 配送ﾊﾟﾀｰﾝCD
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: afChkDayHaisoを流用
'*  更新履歴  : Rev 11.10.19 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'************************************************************************
Dim xTemp
'Index
Dim xCnt				'ﾊﾟﾀｰﾝ件数
Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop			'加算日

'変数
Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

on error resume next
	
	afChkDayHaiso_ZenBumon = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "1" then
	'配送部門(配送ﾊﾟﾀｰﾝ取得)
		xStr = "SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),店舗名称 FROM"
		xStr = xStr & " (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_店舗.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_店舗.店舗CD"
		xStr = xStr & " WHERE M_配送ﾊﾟﾀｰﾝ.企業CD=" & pKigyo
		if pShiire<>"0" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & pShiire
		end if
		if pKbn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & " UNION"
		xStr = xStr & " SELECT M_店舗.店舗CD 配送部門CD,M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_店舗"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & " WHERE M_店舗.企業CD=" & pKigyo
			xStr = xStr & " AND M_店舗.店舗区分=2" 
		if pShiire<>"0" then
			xStr = xStr & " AND M_店舗.店舗CD=" & pShiire 
		end if
		if pKbn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
		xStr = xStr & " ORDER BY 1,2"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xWkNohinDay=pSDate
				xChkTime=""
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				'配送可能かﾁｪｯｸ(引数)
				if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					agintError = 99
					exit function
				end if
				if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
					xNohinKbn=0
					if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
				end if

				if (xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime) or trim(agintNGFoodDispFlg)="1"  then
				'締時間ﾁｪｯｸ
					ReDim Preserve agstrNouhinTbl(9, xCnt)	
					agstrNouhinTbl(0, xCnt) = 999999999							'仕入先CD
					agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
					agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
					agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
					agstrNouhinTbl(4, xCnt) = 0									'営業所CD
					agstrNouhinTbl(5, xCnt) = ""								'締時間
					agstrNouhinTbl(6, xCnt) = xHaisoPtn(0,xRowPtn)				'配送部門CD
					agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
					agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime then
						agstrNouhinTbl(9, xCnt) = 0
					else
						agstrNouhinTbl(9, xCnt) = 1
					end if					
					xCnt = xCnt + 1
					exit for
				end if
			next
		end select
	end if
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "0" then
	'仕入先
		xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),仕入先略称,営業所CD"
		xStr = xStr & " FROM (SELECT M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xStr = xStr & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_店舗仕入先選択"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & pKigyo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_企業仕入先"
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xStr = xStr & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
'		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr & "            FROM ("
		xStr = xStr & "            SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
		xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
		xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
		xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & " LEFT JOIN "
'		xStr = xStr & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "  FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & " UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & ") TBL_企業配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_営業所配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
		xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") TBL_店舗配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
		xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " WHERE 企業CD = " & pKigyo 
		if pKbn<>"" then
			xStr = xStr & " AND 当日納品区分=" & pKbn
		end if
		if pPtn<>"" then
			xStr = xStr & " AND 配送ﾊﾟﾀｰﾝCD=" & pPtn
		end if
		xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
		xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xWkNohinDay=pSDate
				xChkTime=""
				'配送可能かﾁｪｯｸ(引数)
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					agintError = 99
					exit function
				end if
				if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
					xNohinKbn=0
					if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
				end if
				if (xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime) or trim(agintNGFoodDispFlg)="1" then
				'締時間ﾁｪｯｸ
					ReDim Preserve agstrNouhinTbl(9, xCnt)
					agstrNouhinTbl(0, xCnt) = xHaisoPtn(0,xRowPtn)				'仕入先CD
					agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
					agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
					agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
					agstrNouhinTbl(4, xCnt) = xHaisoPtn(5,xRowPtn)				'営業所CD
					agstrNouhinTbl(5, xCnt) = ""								'締時間
					agstrNouhinTbl(6, xCnt) = 0									'配送部門CD
					agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
					agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime then
						agstrNouhinTbl(9, xCnt) = 0
					else
						agstrNouhinTbl(9, xCnt) = 1
					end if
					xCnt = xCnt + 1
				end if
			next
		end select
	end if	
	
	if clng(xCnt)>0 then
		'部門を取得
		Dim xArrBumon()
		If Not afGetBumon(xArrBumon) Then
			Exit Function
		End If
			
		Dim xArrBumonCD()
		ReDim xArrBumonCD(Ubound(xArrBumon,2))
		'取得部門数分繰り返し
		Dim xIdx
		For xIdx = 0 To UBound(xArrBumon,2)
			'部門コードの配列を生成
			xArrBumonCD(xIdx) = xArrBumon(0,xIdx)
		Next

		'WK作成(haisocommon.aspの関数呼出)
		If Not afInsToWk_ZenBumon(pWkTime,pWkSession,xArrBumonCD) Then
			Exit Function
		End If
	end if
	
	afChkDayHaiso_ZenBumon = true
		
End function

function afGetDayHaiso(pWkSession,pWkTime,pKigyo,pTenpo,pBumon,pChiku,pShiire,pHaisoKbn,pSDate)
'************************************************************************
'*  関数名　　: afGetDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 指定発注日の納品日取得
'*  引数　　　: pWkSession : SESSIONID
'*　　　　　　: pWkTime    : WK作成日付
'*　　　　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pBumon	  : 部門CD
'*　　　　　　: pChiku	  : 地区CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pHaisoKbn  : 配送区分(配送部門指定時のみ1)
'*　　　　　　: pSDate	  : 指定発注日
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/10/04 Ver 002 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'************************************************************************
Dim xTemp
'Index
Dim xCnt				'ﾊﾟﾀｰﾝ件数
Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
Dim xDayLoop			'加算日

'変数
Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

on error resume next
	
	afGetDayHaiso = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "1" then
	'配送部門(配送ﾊﾟﾀｰﾝ取得)
		xStr = "SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),店舗名称 FROM"
		xStr = xStr & " (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & "   ON M_配送ﾊﾟﾀｰﾝ.企業CD=M_店舗.企業CD"
		xStr = xStr & "  AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=M_店舗.店舗CD"
		xStr = xStr & " WHERE M_配送ﾊﾟﾀｰﾝ.企業CD=" & pKigyo
		if pShiire<>"0" then
			xStr = xStr & " AND M_配送ﾊﾟﾀｰﾝ.配送部門CD=" & pShiire
		end if
		xStr = xStr & " UNION"
		xStr = xStr & " SELECT M_店舗.店舗CD 配送部門CD,M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD,当日納品区分,M_店舗.店舗名称"
		xStr = xStr & " FROM M_店舗"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "   ON M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "  AND M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & " WHERE M_店舗.企業CD=" & pKigyo
			xStr = xStr & " AND M_店舗.店舗区分=2" 
		if pShiire<>"0" then
			xStr = xStr & " AND M_店舗.店舗CD=" & pShiire 
		end if
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
		xStr = xStr & " ORDER BY 1,2"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				'４週間先までﾁｪｯｸ
				for xDayLoop=0 to 28
					'納品日取得
					xWkNohinDay=Format(DateAdd("d",xDayLoop,pSDate),"yyyy/mm/dd")
					xChkTime=""
					xNohinKbn=xHaisoPtn(3,xRowPtn)
					'配送可能かﾁｪｯｸ(引数)
					if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
					if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
						xNohinKbn=0
						if Not(cfGetHaisoHattyuDay(pKigyo,pTenpo,pChiku,xHaisoPtn(0,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
							agintError = 99
							exit function
						end if
					end if

					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime and agstrVirtualDay < xChkTime then
					'締時間ﾁｪｯｸ
						if (left(xChkTime,10)=agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
						  or (left(xChkTime,10)=Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") and agstrKirikaeTime >= right(xChkTime,5)) then
							ReDim Preserve agstrNouhinTbl(8, xCnt)
							agstrNouhinTbl(0, xCnt) = 999999999							'仕入先CD
							agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
							agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
							agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
							agstrNouhinTbl(4, xCnt) = 0									'営業所CD
							agstrNouhinTbl(5, xCnt) = ""								'締時間
							agstrNouhinTbl(6, xCnt) = xHaisoPtn(0,xRowPtn)				'配送部門CD
							agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
							agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
							xCnt = xCnt + 1
						end if
					'	exit for
					end if
					if (left(xChkTime,10)>agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
					  or (left(xChkTime,10)>Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") and agstrKirikaeTime >= right(xChkTime,5)) then
						exit for
					end if
				next
			next
		end select
	end if
	
	if cstr(pShiire)="0" or cstr(pHaisoKbn) = "0" then
	'仕入先
		xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),当日納品区分,仕入先略称,営業所CD"
		xStr = xStr & " FROM (SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xStr = xStr & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_店舗仕入先選択"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & pKigyo 
		if cstr(pShiire)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & pShiire
		end if
		xStr = xStr & ") M_企業仕入先"
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xStr = xStr & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
'		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr & "            FROM ("
		xStr = xStr & "            SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
		xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
		xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
		xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
		xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
		xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
		xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
		xStr = xStr & "  FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
		xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
		xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
		xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
		xStr = xStr & " UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
'		xStr = xStr & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_企業配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
		xStr = xStr & ") TBL_営業所配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
		xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
		xStr = xStr & ") TBL_店舗配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
		xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD,当日納品区分"
		xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 DESC"
		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				'４週間先までﾁｪｯｸ
				for xDayLoop=0 to 28
					'納品日取得
					xWkNohinDay=Format(DateAdd("d",xDayLoop,pSDate),"yyyy/mm/dd")
					xChkTime=""
					'配送可能かﾁｪｯｸ(引数)
					xNohinKbn=xHaisoPtn(3,xRowPtn)
					if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						agintError = 99
						exit function
					end if
					if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
						xNohinKbn=0
						if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
							agintError = 99
							exit function
						end if
					end if
					if xChkTime<>"" and xChkTime<>"99:99" and xNowTime < xChkTime and agstrVirtualDay < xChkTime then
					'締時間ﾁｪｯｸ
						if (left(xChkTime,10)=agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
						  or (left(xChkTime,10)=Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") and agstrKirikaeTime >= right(xChkTime,5)) then
							ReDim Preserve agstrNouhinTbl(8, xCnt)
							agstrNouhinTbl(0, xCnt) = xHaisoPtn(0,xRowPtn)				'仕入先CD
							agstrNouhinTbl(1, xCnt) = xHaisoPtn(4, xRowPtn)				'仕入先名
							agstrNouhinTbl(2, xCnt) = xWkNohinDay						'納品日
							agstrNouhinTbl(3, xCnt) = agstrToday						'発注日
							agstrNouhinTbl(4, xCnt) = xHaisoPtn(5,xRowPtn)				'営業所CD
							agstrNouhinTbl(5, xCnt) = ""								'締時間
							agstrNouhinTbl(6, xCnt) = 0									'配送部門CD
							agstrNouhinTbl(7, xCnt) = xNohinKbn							'当日納品区分
							agstrNouhinTbl(8, xCnt) = xHaisoPtn(1,xRowPtn)				'配送ﾊﾟﾀｰﾝCD
							xCnt = xCnt + 1
							'exit for
						end if
					end if
					if (left(xChkTime,10)>agstrVirtualDay and agstrKirikaeTime < right(xChkTime,5)) _
					  or (left(xChkTime,10)>Format(dateadd("d",1,agstrVirtualDay),"yyyy/mm/dd") and agstrKirikaeTime >= right(xChkTime,5)) then
						exit for
					end if
				next
			next
		end select
	end if	
	
	if clng(xCnt)>0 then
		'WK作成
		if not(afInsToWk(pWkTime,pWkSession,pBumon)) then exit function
	end if
	afGetDayHaiso = true
		
End function



'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★★　ＷＫ操作　★★★★★★★★★★★★★★★★★★★★★★★★
'★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★

function afInsToWk(pWkTime,pWkSession,pBumon)
'************************************************************************
'*  関数名　　: function afInsToWk() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにデータ保存
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/10 Ver 001 新規作成  by 山村
'*  更新履歴  : 2009/02/04 Rev 9.2.4 携帯発注対応  by 大庭
'*            : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ
Dim xCnt		'ｲﾝﾃﾞｯｸｽ
Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xNewRow		'ｲﾝﾃﾞｯｸｽ
Dim xLoopCnt
Dim xNouhin		'納品日
Dim xTanka		'単価
Dim xEigyo		'営業所CD
Dim xShiireCd	'仕入先CD
Dim xShiireNm	'仕入先名称
Dim xShime		'締時間
Dim xTemp()		'Temp

	afInsToWk = false

	on error resume next

	xCnt=0
	
	'配送ﾊﾟﾀｰﾝﾁｪｯｸ(Loop1)
	for xRow=0 to ubound(agstrNouhinTbl,2)
	
		xNouhin   = agstrNouhinTbl(2, xRow)				'納品日
		xEigyo    = agstrNouhinTbl(4, xRow)				'営業所
		xShiireNm = agstrNouhinTbl(1, xRow)				'仕入先名称
		
		'WKにデータ登録(Loop2)
		for xIdx=0 to ubound(agstrMeisaiTbl,2)

			if Not IsNull(agstrMeisaiTbl(COMM_IRISU,xIdx)) then	'(分岐3)
			'発注可能な仕入先のみ
				
				'配送ﾊﾟﾀｰﾝが一致したﾃﾞｰﾀのみ処理(分岐1) 
				If clng(agstrNouhinTbl(8,xRow)) = clng(agstrMeisaiTbl(COMM_HAISO_PTN,xIdx)) _
						And CLng(agstrNouhinTbl(6,xRow)) = CLng(agstrMeisaiTbl(COMM_HAISOCD,xIdx)) _
						And (CCur(agstrNouhinTbl(0,xRow)) = CCur(agstrMeisaiTbl(COMM_SHIIRECD,xIdx)) Or CCur(agstrNouhinTbl(0,xRow))=999999999) Then
					
					'取扱開始・終了、食材・単価切替チェック
					'      取扱開始日 <= 納品日
					'  AND 取扱終了日 >= 納品日
					'  AND 開始日     <= 納品日
					'  AND 終了日     >  納品日
					If xNouhin <= agstrMeisaiTbl(COMM_TORIEND,xIdx) _
							And xNouhin >= agstrMeisaiTbl(COMM_TORISTA,xIdx) _
							And xNouhin <  agstrMeisaiTbl(COMM_END,xIdx) _
							And xNouhin >= agstrMeisaiTbl(COMM_STA,xIdx) Then
						
						Redim Preserve xTemp(23,xCnt)
						xTemp( 0,xCnt) = agstrMeisaiTbl(COMM_SYOKUCD,xIdx)		'食材CD
						xTemp( 1,xCnt) = agstrMeisaiTbl(COMM_SYOKUNM,xIdx)		'食材名称
						xTemp( 2,xCnt) = agstrMeisaiTbl(COMM_KIKAKU,xIdx)		'規格
						xTemp( 7,xCnt) = agstrMeisaiTbl(COMM_DAICD,xIdx)		'大分類CD
						xTemp( 8,xCnt) = agstrMeisaiTbl(COMM_DAINM,xIdx)		'大分類名称
						xTemp( 9,xCnt) = agstrMeisaiTbl(COMM_CHUCD,xIdx)		'中分類CD
						xTemp(10,xCnt) = agstrMeisaiTbl(COMM_BUNRUICD,xIdx)		'発注分類CD
						xTemp(11,xCnt) = agstrMeisaiTbl(COMM_YUSEN,xIdx)		'優先順位
						xTemp(12,xCnt) = agstrMeisaiTbl(COMM_SHIIRECD,xIdx)		'仕入先CD
						xTemp(13,xCnt) = xShiireNm								'仕入先名称
						xTemp(14,xCnt) = xEigyo									'営業所CD
						xTemp(15,xCnt) = agstrNouhinTbl(3,xRow)					'発注日
						xTemp(16,xCnt) = xNouhin								'納品日
						xTemp(17,xCnt) = agstrMeisaiTbl(COMM_HAISOCD,xIdx)		'配送CD
						xTemp(18,xCnt) = xShime									'締時間
						xTemp(19,xCnt) = agstrMeisaiTbl(COMM_HAISO_PTN,xIdx)	'配送ﾊﾟﾀｰﾝCD
						if ubound(agstrMeisaiTbl)<COMM_KAMOKUCD then
						'通常発注が科目対応するまでの一時対応
							xTemp(20,xCnt) = 0
							xTemp(21,xCnt) = 0
						else
							xTemp(20,xCnt) = agstrMeisaiTbl(COMM_KAMOKUCD,xIdx)	'科目CD
							xTemp(21,xCnt) = aglngKamokuCd						'指定科目CD
						end if
							
						if trim(agintNGFoodDispFlg)="1" then
							xTemp(22,xCnt) = agstrNouhinTbl(9, xRow)
						else
							xTemp(22,xCnt) = 0
						end if
							
						if agstrMeisaiTbl(COMM_HANSEIHIN_KBN,xIdx)="1" then
							'半製品
							xTanka = agstrMeisaiTbl(COMM_HANSEIHIN_GENKA,xIdx)
						else
							xTanka = agstrMeisaiTbl(COMM_TANPO_TANKA,xIdx)
						end if
							
						'配送部門ﾁｪｯｸ(配送部門CD<>0 AND 配送部門CD<>検索店舗CD)
						if clng(agstrMeisaiTbl(COMM_HAISOCD,xIdx))<>0 and clng(agstrMeisaiTbl(COMM_HAISOCD,xIdx))<>clng(aglngTenpoCd) then
							'単価計算(振替新単価開始日<=納品日)
							if agstrMeisaiTbl(COMM_HONBU_NEW_HURIDAY,xIdx)<=xNouhin then
								xCol=2
							else
								xCol=0
							end if
							'振替単価
							select case cint(agstrMeisaiTbl(COMM_HONBU_HURIKAE_KBN+cint(xCol),xIdx))
								case 0	'UP率
									xTanka = ccur(xTanka)*(1+ccur(agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx))/100)		
								case 1	'UP額
									xTanka = ccur(xTanka)+ccur(agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx))		
								case else	'固定金額
									xTanka = agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx)	'店舗新単価
							end select
							xTemp( 3,xCnt) = agstrMeisaiTbl(COMM_HONBU_IRISU,xIdx)		'発注入数
							xTemp( 4,xCnt) = agstrMeisaiTbl(COMM_HONBU_HACHUTANI,xIdx)	'発注単位
							xTemp( 6,xCnt) = agstrMeisaiTbl(COMM_HONBU_TANKATANI,xIdx)	'単価単位
							xTemp(12,xCnt) = 0
						else
							xTemp( 3,xCnt) = agstrMeisaiTbl(COMM_IRISU,xIdx)			'発注入数
							xTemp( 4,xCnt) = agstrMeisaiTbl(COMM_HACHUTANI,xIdx)		'発注単位
							xTemp( 6,xCnt) = agstrMeisaiTbl(COMM_TANKATANI,xIdx)		'単価単位
						end if
						xTemp( 5,xCnt) = xTanka										'単価
						
						'2012.12.21現在ghf020でのみ対応
						If ubound(agstrMeisaiTbl)<COMM_SYOKUNM_KANA Then
							xTemp(23,xCnt) = Null
						Else
							xTemp(23,xCnt) = agstrMeisaiTbl(COMM_SYOKUNM_KANA,xIdx)	'食材ｶﾅ名
						End If
						xCnt=xCnt+1
							
					end if	'(分岐2)
				end if	'(分岐1)
			end if	'(分岐3)
		next	'(Loop2)
	next	'(Loop1)
			
if trim(agintMobileFlg)<>"1" then '携帯発注時はｽﾃｰﾀｽ表示しない
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
end if

	if xCnt>0 then
		for xIdx=0 to xCnt-1
			
			xStr = "INSERT INTO WH_発注入力更新"
			xStr = xStr & "(SESSIONID,作成日時,部門CD"
			xStr = xStr & ",食材CD,食材名,規格"
			xStr = xStr & ",入数,発注単位,単価,調理単位"
			xStr = xStr & ",大分類CD,大分類名,中分類CD,発注分類CD"
			xStr = xStr & ",優先順位"
			xStr = xStr & ",仕入先CD,仕入先名,営業所CD"
			xStr = xStr & ",発注日,納品日"
			xStr = xStr & ",配送部門CD,発注締時間"
			xStr = xStr & ",ID,配送ﾊﾟﾀｰﾝCD"
			xStr = xStr & ",科目CD,指定科目CD"
			xStr = xStr & ",表示区分"
			xStr = xStr & ",ﾛｸﾞｵﾝ日時"
			xStr = xStr & ",食材ｶﾅ名"
			xStr = xStr & ")"
			xStr = xStr & " VALUES "
			xStr = xStr & "('" & pWkSession & "','" & pWkTime & "'," & pBumon
			xStr = xStr & ",'" & xTemp(0,xIdx) & "','" & xTemp(1,xIdx) & "','" & xTemp(2,xIdx) & "'"
			xStr = xStr & ","  & xTemp(3,xIdx) & ",'" & xTemp(4,xIdx) & "'," & xTemp(5,xIdx) & ",'" & xTemp(6,xIdx) & "'"
			xStr = xStr & ","  & xTemp(7,xIdx) & ",'" & xTemp(8,xIdx) & "'," & xTemp(9,xIdx) & "," & xTemp(10,xIdx)
			xStr = xStr & ","  & xTemp(11,xIdx)
			xStr = xStr & ","  & xTemp(12,xIdx) & ",'" & xTemp(13,xIdx) & "'," & xTemp(14,xIdx)
			xStr = xStr & ",'" & xTemp(15,xIdx) & "','" & xTemp(16,xIdx) & "'"
			xStr = xStr & ","  & xTemp(17,xIdx) & ",'" & xTemp(18,xIdx) & "'"
			xStr = xStr & ",'NON'," & xTemp(19,xIdx)
			'科目CD,指定科目CD
			if clng(xTemp(20,xIdx))=clng(xTemp(21,xIdx)) then
				xStr = xStr & "," & xTemp(20,xIdx) & ",0"
			else
				xStr = xStr & "," & xTemp(20,xIdx) & "," & xTemp(21,xIdx)
			end if
			'表示区分
			xStr = xStr & "," & xTemp(22,xIdx)
			'ﾛｸﾞｵﾝ日時
			if trim(agintMobileFlg)<>"1" then
				xStr = xStr & ",''"
			else
				xStr = xStr & ",'" & request("hidWkTime") & "'"
			end if
			'食材ｶﾅ名
			If IsNull(xTemp(23,xIdx)) Then
				xStr = xStr & ",NULL"
			Else
				xStr = xStr & ",'" & xTemp(23,xIdx) & "'"
			End If
			xStr = xStr & ")"
			'Call csOutputLogTxt(err.number, "afInsToWk(haisocommon2.asp):" & err.Description & "【SQL】" & xStr, "Debug","haisocommon2")
			
			objConn.execute(xStr)
			
			'エラーチェック
			if err <> 0 then
				'Response.Write xStr
				'Response.end
				agintError = 99
				exit function
			end if
		next
	end if
if trim(agintMobileFlg)<>"1" then '携帯発注時はｽﾃｰﾀｽ表示しない	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
end if	
	afInsToWk = true

End function

function afInsToWk_ZenBumon(ByVal vWkTime,ByVal vWkSession,ByVal vArrBumonCD())
'************************************************************************
'*  関数名　　: function afInsToWk_ZenBumon() 
'*  機能概要　: ワークテーブルにデータ保存(全部門入力用)
'*  引数　　　: vWkTime			：
'*      　　　: vWkSession		：セッションID
'*      　　　: vArrBumonCD()	：部門コード(配列)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: afInsToWkを流用
'*  更新履歴  : Rev 11.10.6 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'*            : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xCol		'ｲﾝﾃﾞｯｸｽ
Dim xCnt		'ｲﾝﾃﾞｯｸｽ
Dim xRow		'ｲﾝﾃﾞｯｸｽ
Dim xNewRow		'ｲﾝﾃﾞｯｸｽ
Dim xLoopCnt
Dim xNouhin		'納品日
Dim xTanka		'単価
Dim xEigyo		'営業所CD
Dim xShiireCd	'仕入先CD
Dim xShiireNm	'仕入先名称
Dim xShime		'締時間
Dim xTemp()		'Temp

	afInsToWk_ZenBumon = false

	on error resume next

	xCnt=0
	
	'配送ﾊﾟﾀｰﾝﾁｪｯｸ(Loop1)
	for xRow=0 to ubound(agstrNouhinTbl,2)
	
		xNouhin   = agstrNouhinTbl(2, xRow)				'納品日
		xEigyo    = agstrNouhinTbl(4, xRow)				'営業所
		xShiireNm = agstrNouhinTbl(1, xRow)				'仕入先名称
		
		'WKにデータ登録(Loop2)
		for xIdx=0 to ubound(agstrMeisaiTbl,2)

			if Not IsNull(agstrMeisaiTbl(COMM_IRISU,xIdx)) then	'(分岐3)
			'発注可能な仕入先のみ
				
				'配送ﾊﾟﾀｰﾝが一致したﾃﾞｰﾀのみ処理(分岐1) 
				If CLng(agstrNouhinTbl(8,xRow))=CLng(agstrMeisaiTbl(COMM_HAISO_PTN,xIdx)) _
						 And CLng(agstrNouhinTbl(6,xRow))=CLng(agstrMeisaiTbl(COMM_HAISOCD,xIdx)) _
						 And (CCur(agstrNouhinTbl(0,xRow))=CCur(agstrMeisaiTbl(COMM_SHIIRECD,xIdx)) Or CCur(agstrNouhinTbl(0,xRow))=999999999) Then
					
					'取扱開始・終了、食材・単価切替チェック
					'      取扱開始日 <= 納品日
					'  AND 取扱終了日 >= 納品日
					'  AND 開始日     <= 納品日
					'  AND 終了日     >  納品日
					If xNouhin <= agstrMeisaiTbl(COMM_TORIEND,xIdx) _
							And xNouhin >= agstrMeisaiTbl(COMM_TORISTA,xIdx) _
							And xNouhin <  agstrMeisaiTbl(COMM_END,xIdx) _
							And xNouhin >= agstrMeisaiTbl(COMM_STA,xIdx) Then
						
						Redim Preserve xTemp(23,xCnt)
						xTemp( 0,xCnt) = agstrMeisaiTbl(COMM_SYOKUCD,xIdx)		'食材CD
						xTemp( 1,xCnt) = agstrMeisaiTbl(COMM_SYOKUNM,xIdx)		'食材名称
						xTemp( 2,xCnt) = agstrMeisaiTbl(COMM_KIKAKU,xIdx)		'規格
						xTemp( 7,xCnt) = agstrMeisaiTbl(COMM_DAICD,xIdx)		'大分類CD
						xTemp( 8,xCnt) = agstrMeisaiTbl(COMM_DAINM,xIdx)		'大分類名称
						xTemp( 9,xCnt) = agstrMeisaiTbl(COMM_CHUCD,xIdx)		'中分類CD
						xTemp(10,xCnt) = agstrMeisaiTbl(COMM_BUNRUICD,xIdx)		'発注分類CD
						xTemp(11,xCnt) = agstrMeisaiTbl(COMM_YUSEN,xIdx)		'優先順位
						xTemp(12,xCnt) = agstrMeisaiTbl(COMM_SHIIRECD,xIdx)		'仕入先CD
						xTemp(13,xCnt) = xShiireNm								'仕入先名称
						xTemp(14,xCnt) = xEigyo									'営業所CD
						xTemp(15,xCnt) = agstrNouhinTbl(3,xRow)					'発注日
						xTemp(16,xCnt) = xNouhin								'納品日
						xTemp(17,xCnt) = agstrMeisaiTbl(COMM_HAISOCD,xIdx)		'配送CD
						xTemp(18,xCnt) = xShime									'締時間
						xTemp(19,xCnt) = agstrMeisaiTbl(COMM_HAISO_PTN,xIdx)	'配送ﾊﾟﾀｰﾝCD
						if ubound(agstrMeisaiTbl)<COMM_KAMOKUCD then
						'通常発注が科目対応するまでの一時対応
							xTemp(20,xCnt) = 0
							xTemp(21,xCnt) = 0
						else
							xTemp(20,xCnt) = agstrMeisaiTbl(COMM_KAMOKUCD,xIdx)	'科目CD
							xTemp(21,xCnt) = aglngKamokuCd						'指定科目CD
						end if
							
						if trim(agintNGFoodDispFlg)="1" then
							xTemp(22,xCnt) = agstrNouhinTbl(9, xRow)
						else
							xTemp(22,xCnt) = 0
						end if
							
						if agstrMeisaiTbl(COMM_HANSEIHIN_KBN,xIdx)="1" then
							'半製品
							xTanka = agstrMeisaiTbl(COMM_HANSEIHIN_GENKA,xIdx)
						else
							xTanka = agstrMeisaiTbl(COMM_TANPO_TANKA,xIdx)
						end if
							
						'配送部門ﾁｪｯｸ(配送部門CD<>0 AND 配送部門CD<>検索店舗CD)
						if clng(agstrMeisaiTbl(COMM_HAISOCD,xIdx))<>0 and clng(agstrMeisaiTbl(COMM_HAISOCD,xIdx))<>clng(aglngTenpoCd) then
							'単価計算(振替新単価開始日<=納品日)
							if agstrMeisaiTbl(COMM_HONBU_NEW_HURIDAY,xIdx)<=xNouhin then
								xCol=2
							else
								xCol=0
							end if
							'振替単価
							select case cint(agstrMeisaiTbl(COMM_HONBU_HURIKAE_KBN+cint(xCol),xIdx))
							case 0	'UP率
								xTanka = ccur(xTanka)*(1+ccur(agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx))/100)		
							case 1	'UP額
								xTanka = ccur(xTanka)+ccur(agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx))		
							case else	'固定金額
								xTanka = agstrMeisaiTbl(COMM_HONBU_HURIKAE_TANKA+cint(xCol),xIdx)	'店舗新単価
							end select

							xTemp( 3,xCnt) = agstrMeisaiTbl(COMM_HONBU_IRISU,xIdx)		'発注入数
							xTemp( 4,xCnt) = agstrMeisaiTbl(COMM_HONBU_HACHUTANI,xIdx)	'発注単位
							xTemp( 6,xCnt) = agstrMeisaiTbl(COMM_HONBU_TANKATANI,xIdx)	'単価単位
							xTemp(12,xCnt) = 0
						else
							xTemp( 3,xCnt) = agstrMeisaiTbl(COMM_IRISU,xIdx)			'発注入数
							xTemp( 4,xCnt) = agstrMeisaiTbl(COMM_HACHUTANI,xIdx)		'発注単位
							xTemp( 6,xCnt) = agstrMeisaiTbl(COMM_TANKATANI,xIdx)		'単価単位
						end if
						xTemp( 5,xCnt) = xTanka										'単価
						
						'2012.12.21現在ghf020でのみ対応
						If ubound(agstrMeisaiTbl)<COMM_SYOKUNM_KANA Then
							xTemp(23,xCnt) = Null
						Else
							xTemp(23,xCnt) = agstrMeisaiTbl(COMM_SYOKUNM_KANA,xIdx)	'食材ｶﾅ名
						End If
						xCnt=xCnt+1
							
					end if	'(分岐2)
				end if	'(分岐1)
			end if	'(分岐3)
		next	'(Loop2)
	next	'(Loop1)
			
'if trim(agintMobileFlg)<>"1" then '携帯発注時はｽﾃｰﾀｽ表示しない
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
'end if

Dim xIdx_Bumon

	if xCnt>0 then
		for xIdx=0 to xCnt-1
			For xIdx_Bumon = 0 To Ubound(vArrBumonCD)
				
				xStr = "INSERT INTO WH_発注入力更新"
				xStr = xStr & "(SESSIONID,作成日時,部門CD"
				xStr = xStr & ",食材CD,食材名,規格"
				xStr = xStr & ",入数,発注単位,単価,調理単位"
				xStr = xStr & ",大分類CD,大分類名,中分類CD,発注分類CD"
				xStr = xStr & ",優先順位"
				xStr = xStr & ",仕入先CD,仕入先名,営業所CD"
				xStr = xStr & ",発注日,納品日"
				xStr = xStr & ",配送部門CD,発注締時間"
				xStr = xStr & ",ID,配送ﾊﾟﾀｰﾝCD"
				xStr = xStr & ",科目CD,指定科目CD"
				xStr = xStr & ",表示区分"
				xStr = xStr & ",ﾛｸﾞｵﾝ日時"
				xStr = xStr & ",食材ｶﾅ名"
				xStr = xStr & ")"
				xStr = xStr & " VALUES "
				xStr = xStr & "('" & vWkSession & "','" & vWkTime & "'," & vArrBumonCD(xIdx_Bumon)
				xStr = xStr & ",'" & xTemp(0,xIdx) & "','" & xTemp(1,xIdx) & "','" & xTemp(2,xIdx) & "'"
				xStr = xStr & ","  & xTemp(3,xIdx) & ",'" & xTemp(4,xIdx) & "'," & xTemp(5,xIdx) & ",'" & xTemp(6,xIdx) & "'"
				xStr = xStr & ","  & xTemp(7,xIdx) & ",'" & xTemp(8,xIdx) & "'," & xTemp(9,xIdx) & "," & xTemp(10,xIdx)
				xStr = xStr & ","  & xTemp(11,xIdx)
				xStr = xStr & ","  & xTemp(12,xIdx) & ",'" & xTemp(13,xIdx) & "'," & xTemp(14,xIdx)
				xStr = xStr & ",'" & xTemp(15,xIdx) & "','" & xTemp(16,xIdx) & "'"
				xStr = xStr & ","  & xTemp(17,xIdx) & ",'" & xTemp(18,xIdx) & "'"
				xStr = xStr & ",'NON'," & xTemp(19,xIdx)
				'科目CD,指定科目CD
				if clng(xTemp(20,xIdx))=clng(xTemp(21,xIdx)) then
					xStr = xStr & "," & xTemp(20,xIdx) & ",0"
				else
					xStr = xStr & "," & xTemp(20,xIdx) & "," & xTemp(21,xIdx)
				end if
				'表示区分
				xStr = xStr & "," & xTemp(22,xIdx)
				'ﾛｸﾞｵﾝ日時
				if trim(agintMobileFlg)<>"1" then
					xStr = xStr & ",''"
				else
					xStr = xStr & ",'" & request("hidWkTime") & "'"
				end if
				'食材ｶﾅ名
				If IsNull(xTemp(23,xIdx)) Then
					xStr = xStr & ",NULL"
				Else
					xStr = xStr & ",'" & xTemp(23,xIdx) & "'"
				End If
				xStr = xStr & ")"
				'Call csOutputLogTxt(err.number, "afInsToWk_ZenBumon(haisocommon2.asp):" & err.Description & "【SQL】" & xStr, "Debug","haisocommon2")
				
				objConn.execute(xStr)
				
				'エラーチェック
				if err <> 0 then
					'Response.Write xStr
					'Response.end
					agintError = 99
					exit function
				end if
			Next
		next
	end if

if trim(agintMobileFlg)<>"1" then '携帯発注時はｽﾃｰﾀｽ表示しない	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
end if	

	afInsToWk_ZenBumon = true

End function

function afUpdData()
'************************************************************************
'*  関数名      : afUpdData() 
'*  機能概要    : H_発注Fにデータ登録
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2003/12/04 Ver 001 版数を001とする  by 山村
'*              : 2005/11/07 Ver 002 配送ﾊﾟﾀｰﾝが設定されていて、直近の納品日が同一納品日になる場合のバグ修正  by 山村
'*              : 2006/04/11 Ver 003 発注済額も発注金額としてセットされるバグ修正  by 山村
'*              : 2007/05/17 Ver 004 締済みのﾁｪｯｸを追加  by 山村
'*              : 2007/06/06 Ver 7.5.30 発注入力摘要文言追加対応  by 飯塚
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*              : Rev 14.2.12 新受発注対応（配送パターンCD追加） by 土井
'************************************************************************
	Dim xSql				'SQL
	Dim xTemp				'Temp
	Dim xRow				'INDEX
	Dim xUpdIdx				'INDEX
	Dim xUpdShiire()		'更新対象仕入先
	Dim xWkData()			'更新対照ﾃﾞｰﾀ
	Dim xChkTime			'更新ﾁｪｯｸ時間	
	Dim xUpdDate			'更新日付
	Dim xShimeTime()		'締時間
	Dim xShimeFlg			'締またぎﾌﾗｸﾞ
	Dim xAryTemp()			'Temp
	Dim xToDay				'本日度
	Dim xTempMoney
	Dim xUpdCount
	Dim xCommitFlag
	
On Error Resume Next
	
	afUpdData = False

	'自動発注区分の取得
	xSql = ""
	xSql = xSql & "SELECT 地区CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd 
	Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)		
		Case SQL_DATA_NONE
			agintError = 98
			Exit Function
		Case SQL_NG
			agintError = 99
			Exit Function
		Case SQL_SUCCESS
			aglngChikuCd = xAryTemp(0, 0)
	End Select

	'更新対象仕入先検索
	xSql = ""
	xSql = xSql & "SELECT 納品日"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 配送部門CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "  FROM WH_発注入力更新"
	xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & " GROUP BY 納品日,仕入先CD,配送部門CD,仕入先名,営業所CD,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " ORDER BY 仕入先CD,配送部門CD,納品日"
	Select Case cfMkArraySearchData(xSql, xTemp, xUpdShiire, False)	
		Case SQL_DATA_NONE
			Call asKoushinHTML(5, "")
			Exit Function
		Case SQL_NG
			agintError = 99
			Exit Function
	End Select
	
	'仕入先(営業所,配送部門,納品日)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
	'他ﾕｰｻﾞからの更新ﾁｪｯｸ
		xSql = "SELECT 締日時 FROM H_発注F "
		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & " AND 部門CD = " & aglngBumonCd & " "
		xSql = xSql & "AND ((更新日付 > '" & agstrChkTime & "' AND 発注締ﾌﾗｸﾞ = 0) "
		xSql = xSql & "OR (締日時 <> '' AND CONVERT(varchar,ID) IN (SELECT ID FROM WH_発注入力更新"
		xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "' "
		xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
		xSql = xSql & "   AND 納品日 = '" & xUpdShiire(0,xRow) & "' "
		xSql = xSql & "   AND 仕入先CD = " & xUpdShiire(1,xRow) & " "
		xSql = xSql & "   AND 配送部門CD = " & xUpdShiire(2,xRow) & "))) "
		xSql = xSql & "AND 納品日 = '" & xUpdShiire(0,xRow) & "' "
		xSql = xSql & "AND 仕入先CD = " & xUpdShiire(1,xRow) & " "
		xSql = xSql & "AND 本部配送部門CD = " & xUpdShiire(2,xRow) 
		xSql = xSql & " ORDER BY 締日時 DESC"
		select case cfGetSearchData(xSql,xTemp,false)
		case SQL_SUCCESS
			if xTemp<>"" then
				'締済み
				call asKoushinHTML(8,"")
			else
				'他ユーザからの更新有り,更新は不可
				call asKoushinHTML(4,"")
			end if
			exit function
		case SQL_NG
			agintError = 99
			exit function
		end select
	next

	if cstr(agstrKirikaeTime) >= cstr(mid(agstrChkTime,12,5)) then
		xToDay = left(dateadd("d",-1,agstrChkTime),10)
	else
		'システム日付
		xToDay = left(agstrChkTime,10)
	end if
	
	'変数初期化
	agErrCnt=0
	xUpdCount = 0
	
	'仕入先(営業所、配送部門)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	'更新日付
		xShimeFlg = false	'初期化
		'仕入先
		if xUpdShiire(2,xRow)="0" then
			'発注締時間(通常)の取得
			xTemp=""
			'通常ﾁｪｯｸ
			if not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) then exit function
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
					redim preserve agstrHyojiTbl(2,agErrCnt)
					agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrHyojiTbl(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			if xShimeFlg=false then
				xTemp=""	'初期化
				'当日ﾁｪｯｸ
				if not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) then exit function
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
						redim preserve agstrHyojiTbl(2,agErrCnt)
						agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrHyojiTbl(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
		else
		'配送部門
			xTemp=""
			'通常ﾁｪｯｸ
			if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) then exit function
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
					redim preserve agstrHyojiTbl(2,agErrCnt)
					agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrHyojiTbl(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			if xShimeFlg=false then
				xTemp=""	'初期化
				'当日ﾁｪｯｸ
				if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) then exit function
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
						redim preserve agstrHyojiTbl(2,agErrCnt)
						agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrHyojiTbl(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
		end if

		If xShimeFlg = False Then
			'WKからﾃﾞｰﾀ取得
			xSql = ""
			xSql = xSql & "SELECT 仕入先CD"
			xSql = xSql & "     , 二次店仕入先CD"
			xSql = xSql & "     , 配送部門CD"
			xSql = xSql & "     , 納品日"
			xSql = xSql & "     , 食材CD"
			xSql = xSql & "     , 発注量"
			xSql = xSql & "     , ID"
			xSql = xSql & "     , 金額"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 仕入先名"
			xSql = xSql & "     , isNull(WH_発注入力更新.営業所CD, 0)"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 指定科目CD"
			xSql = xSql & "     , 単価"
			xSql = xSql & "     , 入数"
			xSql = xSql & "     , 摘要CD"
			xSql = xSql & "     , 摘要文言"
			'Rev 14.2.12 start add 新受発注対応
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
			'Rev 14.2.12 end
			xSql = xSql & "  FROM WH_発注入力更新 "
			xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
			xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "' "
			xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
			xSql = xSql & "   AND 仕入先CD = " & xUpdShiire(1,xRow) 
			xSql = xSql & "   AND 配送部門CD = " & xUpdShiire(2,xRow) 
			xSql = xSql & "   AND 納品日 = '" & xUpdShiire(0,xRow) & "'" 
			xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = " & xUpdShiire(5,xRow) 
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTemp, xWkData, False)	
				Case SQL_SUCCESS
					'***** ﾄﾗﾝｻﾞｸｼｮﾝ開始 *****
					objConn.BeginTrans
					xCommitFlag = False
					For xUpdIdx = 0 To UBound(xWkData,2)
						'摘要CDがnullなら0と置き換える
						If IsNull(xWkData(15,xUpdIdx)) Then
							xWkData(15,xUpdIdx) = 0
						End If
						'金額計算
						xTempMoney = CCur(xWkData(13,xUpdIdx)) * CCur(xWkData(5,xUpdIdx)) * CCur(xWkData(14,xUpdIdx))
						'SQL初期化
						xSql = ""
						If xWkData(6,xUpdIdx) = "NEW" Then
							'登録(発注量が0なら登録しない)
							If CStr(xWkData(5,xUpdIdx)) <> "0" Then
								xSql = xSql & "INSERT INTO H_発注F"
								xSql = xSql & "     ( 企業CD"
								xSql = xSql & "     , 店舗CD"
								xSql = xSql & "     , 部門CD"
								xSql = xSql & "     , 科目CD"
								xSql = xSql & "     , 仕入先CD"
								xSql = xSql & "     , 二次店仕入先CD"
								xSql = xSql & "     , 本部配送部門CD"
								xSql = xSql & "     , 発注日"
								xSql = xSql & "     , 納品日"
								xSql = xSql & "     , 企業伝票番号"
								xSql = xSql & "     , 仕入先伝票番号"
								xSql = xSql & "     , 企業食材CD"
								xSql = xSql & "     , 発注数量"
								xSql = xSql & "     , 発注締ﾌﾗｸﾞ"
								xSql = xSql & "     , 締日時"
								xSql = xSql & "     , ﾕｰｻﾞID"
								xSql = xSql & "     , 更新日付"
								xSql = xSql & "     , 発注金額"
								xSql = xSql & "     , 営業所CD"
								xSql = xSql & "     , 摘要CD"
								xSql = xSql & "     , 摘要文言"
								'Rev 14.2.12 start add 新受発注対応
								xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
								'Rev 14.2.12 end
								xSql = xSql & ") VALUES ("
								xSql = xSql & "        " & aglngKigyoCd
								xSql = xSql & "     ,  " & aglngTenpoCd
								xSql = xSql & "     ,  " & aglngBumonCd
								xSql = xSql & "     ,  " & xWkData(12,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(0,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(1,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(2,xUpdIdx)
								xSql = xSql & "     , '" & agstrToday & "'"
								xSql = xSql & "     , '" & xWkData(3,xUpdIdx) & "'"
								xSql = xSql & "     , 0"
								xSql = xSql & "     , 0"
								xSql = xSql & "     , '" & xWkData(4,xUpdIdx) & "'"
								xSql = xSql & "     ,  " & xWkData(5,xUpdIdx)
								xSql = xSql & "     , 0"
								xSql = xSql & "     , Null"
								xSql = xSql & "     , '" & aglngUserCd & "'"
								xSql = xSql & "     , '" & xUpdDate & "'"
								xSql = xSql & "     ,  " & xTempMoney
								xSql = xSql & "     ,  " & xWkData(10,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(15,xUpdIdx)
								xSql = xSql & "     , '" & xWkData(16,xUpdIdx) & "'"
								'Rev 14.2.12 start add 新受発注対応
								xSql = xSql & "     ,  " & xWkData(17,xUpdIdx)
								'Rev 14.2.12 end
								xSql = xSql & ")"
							End If
						Else
							'更新
							xSql = xSql & "UPDATE H_発注F"
							xSql = xSql & "   SET 発注数量 =  " & xWkData(5,xUpdIdx)
							xSql = xSql & "     , ﾕｰｻﾞID   = '" & aglngUserCd & "'"
							xSql = xSql & "     , 更新日付 = '" & xUpdDate & "'"
							xSql = xSql & "     , 発注金額 =  " & xTempMoney
							xSql = xSql & "     , 摘要CD   =  " & xWkData(15,xUpdIdx)
							xSql = xSql & "     , 摘要文言 = '" & xWkData(16,xUpdIdx) & "'"
							'Rev 14.2.12 start add 新受発注対応
							xSql = xSql & "     ,  配送ﾊﾟﾀｰﾝCD = " & xWkData(17,xUpdIdx)
							'Rev 14.2.12 end
							xSql = xSql & " WHERE ID = " & xWkData(6,xUpdIdx)
						End If
						'SQL実行
						If xSql <> "" Then
							objConn.execute xSql
							'操作ログ出力(更新実行)
							Call asPutUserActionLog_Update(xWkData(3,xUpdIdx), xWkData(4,xUpdIdx), xWkData(5,xUpdIdx), xTempMoney, (xWkData(6,xUpdIdx) = "NEW"))
							'更新件数カウントアップ
							xUpdCount = xUpdCount + 1
							xCommitFlag = True
							'ｴﾗｰﾁｪｯｸ
							If err<>0 Then
								'***** ﾛｰﾙﾊﾞｯｸ *****
								objConn.RollbackTrans
								'操作ログ出力(ロールバック)
								Call csPutUserActionLog(SESSION("PROCID"), "ロールバック")
								agintError = 99
								Exit Function
							End If
						End If
					Next
					'***** ｺﾐｯﾄ *****
					objConn.CommitTrans
					'操作ログ出力(コミット)
					If xCommitFlag Then
						Call csPutUserActionLog(SESSION("PROCID"), "コミット")
					End If
					
				Case SQL_NG
					agintError = 99
					Exit Function
					
			End Select
			
		End If
	Next
	
	'操作ログ出力(更新完了)
	Call asPutUserActionLog_Update_End(xUpdCount)
	
	'H_発注Fのデータと同期がとれなくなる時があるのでワークを削除する
	xStr = "DELETE FROM WH_発注入力更新 "
	xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
'	objConn.execute(xStr)
	if err <> 0 then
		call asKoushinHTML(1,"")
		exit function
	end if
	
	'正常終了
	afUpdData = True
	
End Function

function afUpdData_ZenBumon()
'************************************************************************
'*  関数名　　: afUpdData_ZenBumon() 
'*  機能概要　: H_発注Fにデータ登録(全部門入力用)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: afUpdDataを流用
'*  更新履歴  : Rev 11.10.7 新規作成(複数部門入力対応(仕入先発注)) by 田坂
'*            : Rev 14.2.12 新受発注対応（配送パターンCD追加） by 土井
'************************************************************************
	Dim xSql				'SQL
	Dim xTemp				'Temp
	Dim xRow				'INDEX
	Dim xUpdIdx				'INDEX
	Dim xUpdShiire()		'更新対象仕入先
	Dim xWkData()			'更新対照ﾃﾞｰﾀ
	Dim xChkTime			'更新ﾁｪｯｸ時間	
	Dim xUpdDate			'更新日付
	Dim xShimeTime()		'締時間
	Dim xShimeFlg			'締またぎﾌﾗｸﾞ
	Dim xAryTemp()			'Temp
	Dim xToDay				'本日度
	Dim xUpdCount
	Dim xTempMoney
	Dim xCommitFlag

On Error Resume Next
	
	afUpdData_ZenBumon = False

	'自動発注区分の取得
	xSql = ""
	xSql = xSql & "SELECT 地区CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd 
	Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		Case SQL_DATA_NONE
			agintError = 98
			Exit Function
		Case SQL_NG
			agintError = 99
			Exit Function
		Case SQL_SUCCESS
			aglngChikuCd = xAryTemp(0, 0)
	End Select

	'更新対象仕入先検索
	xSql = ""
	xSql = xSql & "SELECT 納品日"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 配送部門CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "  FROM WH_発注入力更新"
	xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " GROUP BY 納品日,仕入先CD,配送部門CD,仕入先名,営業所CD,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " ORDER BY 仕入先CD,配送部門CD,納品日"
	Select Case cfMkArraySearchData(xSql, xTemp, xUpdShiire, False)	
		Case SQL_DATA_NONE
			Call asKoushinHTML(5, "")
			Exit Function
		Case SQL_NG
			agintError = 99
			Exit Function
	End Select
	
	'仕入先(営業所,配送部門,納品日)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
	'他ﾕｰｻﾞからの更新ﾁｪｯｸ
		xSql = "SELECT 締日時 FROM H_発注F "
		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "AND ((更新日付 > '" & agstrChkTime & "' AND 発注締ﾌﾗｸﾞ = 0) "
		xSql = xSql & "OR (締日時 <> '' AND CONVERT(varchar,ID) IN (SELECT ID FROM WH_発注入力更新"
		xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "' "
		xSql = xSql & "   AND 納品日 = '" & xUpdShiire(0,xRow) & "' "
		xSql = xSql & "   AND 仕入先CD = " & xUpdShiire(1,xRow) & " "
		xSql = xSql & "   AND 配送部門CD = " & xUpdShiire(2,xRow) & "))) "
		xSql = xSql & "AND 納品日 = '" & xUpdShiire(0,xRow) & "' "
		xSql = xSql & "AND 仕入先CD = " & xUpdShiire(1,xRow) & " "
		xSql = xSql & "AND 本部配送部門CD = " & xUpdShiire(2,xRow) 
		xSql = xSql & " ORDER BY 締日時 DESC"
		select case cfGetSearchData(xSql,xTemp,false)
		case SQL_SUCCESS
			if xTemp<>"" then
				'締済み
				call asKoushinHTML(8,"")
			else
				'他ユーザからの更新有り,更新は不可
				call asKoushinHTML(4,"")
			end if
			exit function
		case SQL_NG
			agintError = 99
			exit function
		end select
	next

	if cstr(agstrKirikaeTime) >= cstr(mid(agstrChkTime,12,5)) then
		xToDay = left(dateadd("d",-1,agstrChkTime),10)
	else
	'システム日付
		xToDay = left(agstrChkTime,10)
	end if
	
	'変数初期化
	agErrCnt=0
	xUpdCount = 0
	
	'仕入先(営業所、配送部門)単位での更新
	for xRow=0 to ubound(xUpdShiire,2)
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	'更新日付
		xShimeFlg = false	'初期化
		'仕入先
		if xUpdShiire(2,xRow)="0" then
			'発注締時間(通常)の取得
			xTemp=""
			'通常ﾁｪｯｸ
			if not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) then exit function
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
					redim preserve agstrHyojiTbl(2,agErrCnt)
					agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrHyojiTbl(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			if xShimeFlg=false then
				xTemp=""	'初期化
				'当日ﾁｪｯｸ
				if not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) then exit function
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
						redim preserve agstrHyojiTbl(2,agErrCnt)
						agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrHyojiTbl(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
		else
		'配送部門
			xTemp=""
			'通常ﾁｪｯｸ
			if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) then exit function
			if xTemp<>"" then
				'締時間またぎﾁｪｯｸ
				if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
					xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
				else
					xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
				end if
				if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
					redim preserve agstrHyojiTbl(2,agErrCnt)
					agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrHyojiTbl(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = true
				end if
			end if
			if xShimeFlg=false then
				xTemp=""	'初期化
				'当日ﾁｪｯｸ
				if not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) then exit function
				if xTemp<>"" then
					'締時間またぎﾁｪｯｸ
					if cstr(xTemp) < cstr(mid(agstrChkTime,12,5)) then
						xChkTime = Format(dateadd("d",1,agstrChkTime),"yyyy/mm/dd") & " " & xTemp
					else
						xChkTime = Format(agstrChkTime,"yyyy/mm/dd") & " " & xTemp
					end if
					if xChkTime > agstrChkTime and xChkTime <= xUpdDate then
						redim preserve agstrHyojiTbl(2,agErrCnt)
						agstrHyojiTbl(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrHyojiTbl(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrHyojiTbl(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = true
					end if
				end if
			end if
		end if

		If xShimeFlg = False Then
			'WKからﾃﾞｰﾀ取得
			xSql = ""
			xSql = xSql & "SELECT 仕入先CD"
			xSql = xSql & "     , 二次店仕入先CD"
			xSql = xSql & "     , 配送部門CD"
			xSql = xSql & "     , 納品日"
			xSql = xSql & "     , 食材CD"
			xSql = xSql & "     , 発注量"
			xSql = xSql & "     , ID"
			xSql = xSql & "     , 金額"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 仕入先名"
			xSql = xSql & "     , ISNULL(WH_発注入力更新.営業所CD, 0)"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 指定科目CD"
			xSql = xSql & "     , 単価"
			xSql = xSql & "     , 入数"
			xSql = xSql & "     , 摘要CD"
			xSql = xSql & "     , 摘要文言"
			xSql = xSql & "     , 部門CD"
			'Rev 14.2.12 start add 新受発注対応
			xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
			'Rev 14.2.12 end
			xSql = xSql & " FROM WH_発注入力更新 "
			xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
			xSql = xSql & "  AND 作成日時 = '" & agstrWkTime & "' "
			xSql = xSql & "  AND 仕入先CD = " & xUpdShiire(1,xRow) 
			xSql = xSql & "  AND 配送部門CD = " & xUpdShiire(2,xRow) 
			xSql = xSql & "  AND 納品日 = '" & xUpdShiire(0,xRow) & "'" 
			xSql = xSql & "  AND 配送ﾊﾟﾀｰﾝCD = " & xUpdShiire(5,xRow) 
			Select Case cfMkArraySearchData(xSql, xTemp, xWkData, False)	
				Case SQL_SUCCESS
					'***** ﾄﾗﾝｻﾞｸｼｮﾝ開始 *****
					objConn.BeginTrans
					xCommitFlag = False
					For xUpdIdx = 0 To UBound(xWkData,2)
						'摘要CDがnullなら0と置き換える
						If IsNull(xWkData(15,xUpdIdx)) Then
							xWkData(15,xUpdIdx) = 0
						End If
						'金額計算
						xTempMoney = CCur(xWkData(13,xUpdIdx)) * CCur(xWkData(5,xUpdIdx)) * CCur(xWkData(14,xUpdIdx))
						'SQL初期化
						xSql = ""
						'登録SQL作成
						If xWkData(6,xUpdIdx) = "NEW" Then
							'登録(発注量が0なら登録しない)
							If CStr(xWkData(5,xUpdIdx)) <> "0" Then
								xSql = xSql & "INSERT INTO H_発注F"
								xSql = xSql & "     ( 企業CD"
								xSql = xSql & "     , 店舗CD"
								xSql = xSql & "     , 部門CD"
								xSql = xSql & "     , 科目CD"
								xSql = xSql & "     , 仕入先CD"
								xSql = xSql & "     , 二次店仕入先CD"
								xSql = xSql & "     , 本部配送部門CD"
								xSql = xSql & "     , 発注日"
								xSql = xSql & "     , 納品日"
								xSql = xSql & "     , 企業伝票番号"
								xSql = xSql & "     , 仕入先伝票番号"
								xSql = xSql & "     , 企業食材CD"
								xSql = xSql & "     , 発注数量"
								xSql = xSql & "     , 発注締ﾌﾗｸﾞ"
								xSql = xSql & "     , 締日時"
								xSql = xSql & "     , ﾕｰｻﾞID"
								xSql = xSql & "     , 更新日付"
								xSql = xSql & "     , 発注金額"
								xSql = xSql & "     , 営業所CD"
								xSql = xSql & "     , 摘要CD"
								xSql = xSql & "     , 摘要文言"
								'Rev 14.2.12 start add 新受発注対応
								xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
								'Rev 14.2.12 end
								xSql = xSql & ") VALUES ( "
								xSql = xSql & "        " & aglngKigyoCd
								xSql = xSql & "     ,  " & aglngTenpoCd
								xSql = xSql & "     ,  " & xWkData(17,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(12,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(0,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(1,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(2,xUpdIdx)
								xSql = xSql & "     , '" & agstrToday & "'"
								xSql = xSql & "     , '" & xWkData(3,xUpdIdx) & "'"
								xSql = xSql & "     , 0"
								xSql = xSql & "     , 0"
								xSql = xSql & "     , '" & xWkData(4,xUpdIdx) & "'"
								xSql = xSql & "     ,  " & xWkData(5,xUpdIdx)
								xSql = xSql & "     , 0"
								xSql = xSql & "     , Null"
								xSql = xSql & "     , '" & aglngUserCd & "'"
								xSql = xSql & "     , '" & xUpdDate & "'"
								xSql = xSql & "     ,  " & xTempMoney
								xSql = xSql & "     ,  " & xWkData(10,xUpdIdx)
								xSql = xSql & "     ,  " & xWkData(15,xUpdIdx)
								xSql = xSql & "     , '" & xWkData(16,xUpdIdx) &"'"
								'Rev 14.2.12 start add 新受発注対応
								xSql = xSql & "     ,  " & xWkData(18,xUpdIdx)
								'Rev 14.2.12 end
								xSql = xSql & ")"
							End If
						Else
							'更新
							xSql = xSql & "UPDATE H_発注F"
							xSql = xSql & "   SET 発注数量 =  " & xWkData(5,xUpdIdx)
							xSql = xSql & "     , ﾕｰｻﾞID   = '" & aglngUserCd & "'"
							xSql = xSql & "     , 更新日付 = '" & xUpdDate & "'"
							xSql = xSql & "     , 発注金額 =  " & xTempMoney
							xSql = xSql & "     , 摘要CD   =  " & xWkData(15,xUpdIdx)
							xSql = xSql & "     , 摘要文言 = '" & xWkData(16,xUpdIdx) & "'"
							'Rev 14.2.12 start add 新受発注対応
							xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD = " & xWkData(18,xUpdIdx)
							'Rev 14.2.12 end
							xSql = xSql & " WHERE ID = " & xWkData(6,xUpdIdx)
						End If
						'SQL実行
						If xSql <> "" Then
							objConn.execute xSql
							'更新件数カウントアップ
							xUpdCount = xUpdCount + 1
							xCommitFlag = True
							'操作ログ出力(更新実行)
							Call asPutUserActionLog_Update_AllBumon(xWkData(3,xUpdIdx), xWkData(4,xUpdIdx), xWkData(17,xUpdIdx), xWkData(5,xUpdIdx), xTempMoney, (xWkData(6,xUpdIdx) = "NEW"))
							'ｴﾗｰﾁｪｯｸ
							If err<>0 Then
								'***** ﾛｰﾙﾊﾞｯｸ *****
								objConn.RollbackTrans
								'操作ログ出力(ロールバック)
								Call csPutUserActionLog(SESSION("PROCID"), "ロールバック")
								agintError = 99
								Exit Function
							End If
						End If
					Next
					
					'***** ｺﾐｯﾄ *****
					objConn.CommitTrans
					'操作ログ出力(コミット)
					If xCommitFlag Then
						Call csPutUserActionLog(SESSION("PROCID"), "コミット")
					End If
					
				Case SQL_NG
					agintError = 99
					Exit Function
			End Select
		End If	
	Next
	
	'操作ログ出力(更新完了)
	Call asPutUserActionLog_Update_End(xUpdCount)
	
	
	'H_発注Fのデータと同期がとれなくなる時があるのでワークを削除する
	xStr = "DELETE FROM WH_発注入力更新 "
	xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
'	objConn.execute(xStr)
	if err <> 0 then
		call asKoushinHTML(1,"")
		exit function
	end if
	
	'正常終了
	afUpdData_ZenBumon = True
	
End Function




'-------------------------------------------------------------------------
' 発注ログ出力用関数
'-------------------------------------------------------------------------

Sub asPutUserActionLog_Update(ByVal vNouhinDay, ByVal vShokuzaiCd, ByVal vSuuryou, ByVal vKingaku, ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : 操作ログ出力(更新)
'*  引数        : vNouhinDay ：納品日
'*              : vShokuzaiCd：食材CD
'*              : vSuuryou   ：数量
'*              : vKingaku   ：金額
'*              : vShinkiFlg ：新規フラグ
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Dim xContent
    xContent = ""
    xContent = xContent & "  食材CD：" & Left(vShokuzaiCd & Space(13), 13)
    xContent = xContent & "  納品日：" & vNouhinDay
    xContent = xContent & "  数量：" & vSuuryou
    xContent = xContent & "  金額：" & vKingaku
    If vShinkiFlg = True Then
        xContent = xContent & "  (新規)"
    End If
    Call csPutUserActionLog(SESSION("PROCID"), xContent)
End Sub

Sub asPutUserActionLog_Update_AllBumon(ByVal vNouhinDay, ByVal vShokuzaiCd, ByVal vBumonCd, ByVal vSuuryou, ByVal vKingaku, ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_AllBumon
'*  機能概要    : 操作ログ出力(更新) - 全部門専用
'*  引数        : vNouhinDay ：納品日
'*              : vShokuzaiCd：食材CD
'*              : vBumonCD   ：部門CD
'*              : vSuuryou   ：数量
'*              : vKingaku   ：金額
'*              : vShinkiFlg ：新規フラグ
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Dim xContent
    xContent = ""
    xContent = xContent & "  食材CD：" & Left(vShokuzaiCd & Space(13), 13)
    xContent = xContent & "  納品日：" & vNouhinDay
    xContent = xContent & "  部門CD：" & Left(vBumonCd & Space(4), 4)
    xContent = xContent & "  数量：" & vSuuryou
    xContent = xContent & "  金額：" & vKingaku
    If vShinkiFlg = True Then
        xContent = xContent & "  (新規)"
    End If
    Call csPutUserActionLog(SESSION("PROCID"), xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : 操作ログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), "  更新処理終了 [" & vUpdateCount & "件]")
End Sub

%>



