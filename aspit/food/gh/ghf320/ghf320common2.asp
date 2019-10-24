<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名    : ghf320common2.asp
'*  機能概要　　　: 共通処理（在庫照会_入出庫明細用）
'*  備考　　　　　:
'*  更新履歴　　　: 2010/10/27 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴      : 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*          　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'*                : Rev 15.3.16  明細単位・賞味期限単位の理論在庫数が不正になる不具合を修正 by 田坂
'************************************************************************
%>

<%
Function afInsertRironZaikoWorkSql()
'************************************************************************
'*  関数名　　: Function afInsertRironZaikoWorkSql() 
'*  機能概要　: 明細単位表示の場合、指定条件での理論在庫数を取得しInsert
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'*            : Rev 15.3.16  明細単位の理論在庫数が不正になる不具合を修正 by 田坂
'************************************************************************
Dim xSql	'SQL文

	afInsertRironZaikoWorkSql = ""

	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_入出庫明細"
	xSql = xSql & " (SESSIONID"
	xSql = xSql & ", 作成日時"
	xSql = xSql & ", 業者CD"
	xSql = xSql & ", 営業所CD"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 業者食材CD"
	xSql = xSql & ", 入出庫年月"
	xSql = xSql & ", 賞味期限"
	xSql = xSql & ", ﾛｯﾄ番号"
	xSql = xSql & ", ﾃﾞｰﾀ種別"
	xSql = xSql & ", ﾃﾞｰﾀ区分"
	xSql = xSql & ", 数量"
	xSql = xSql & ", 理論在庫数"
	xSql = xSql & ", 入庫数"
	xSql = xSql & ", 入庫予定数"
	xSql = xSql & ", 出庫確定数"
	xSql = xSql & ", 出庫予定数"
	xSql = xSql & ", 出荷可能期限)"
	'Select句
	xSql = xSql & " SELECT DISTINCT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", " & aglngKigyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", ''"
	xSql = xSql & ", ''"
	xSql = xSql & ", ''"
	xSql = xSql & ", ''"
	xSql = xSql & ", 99"
	xSql = xSql & ", 0"
	xSql = xSql & ", ("

	'**理論在庫数
	xSql = xSql & "		SELECT ISNULL(SUM(理論残),0) - "
	''From以降の入出庫Fの数量を減算
	xSql = xSql & "			("
	xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "			FROM G_卸在庫入出庫F"
	xSql = xSql & "			WHERE G_卸在庫入出庫F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "			  AND G_卸在庫入出庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND G_卸在庫入出庫F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "	      AND G_卸在庫入出庫F.企業CD = " & aglngKigyoCd
	end if
	xSql = xSql & "			  AND G_卸在庫入出庫F.年月日 >= '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "		      AND (CASE WHEN G_卸在庫入出庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫入出庫F.賞味期限 END) >= '" & agstrSyomikigenFrom & "'"
	xSql = xSql & "           AND (CASE WHEN G_卸在庫入出庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫入出庫F.賞味期限 END) <= '" & agstrSyomikigenTo & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	      AND G_卸在庫入出庫F.ロット番号 >= '" & agstrLotNoFrom & "'"
		if agstrLotNoTo <> "" then
			xSql = xSql & "	  AND G_卸在庫入出庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	else
		if agstrLotNoTo <> "" then
			xSql = xSql & "	  AND G_卸在庫入出庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	end if
	xSql = xSql & "			)"
	''入庫未確定の数量を加算
	xSql = xSql & "	      + ("
	xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "			FROM G_卸在庫入庫予定F"
	xSql = xSql & "			WHERE G_卸在庫入庫予定F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "			  AND G_卸在庫入庫予定F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND G_卸在庫入庫予定F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.企業CD = " & aglngKigyoCd
	end if
	xSql = xSql & "			  AND G_卸在庫入庫予定F.年月日 < '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "           AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "		      AND (CASE WHEN G_卸在庫入庫予定F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫入庫予定F.賞味期限 END) >= '" & agstrSyomikigenFrom & "'"
	xSql = xSql & "           AND (CASE WHEN G_卸在庫入庫予定F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫入庫予定F.賞味期限 END) <= '" & agstrSyomikigenTo & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.ロット番号 >= '" & agstrLotNoFrom & "'"
		if agstrLotNoTo <> "" then
			xSql = xSql & "	  AND G_卸在庫入庫予定F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	else
		if agstrLotNoTo <> "" then
			xSql = xSql & "	  AND G_卸在庫入庫予定F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	end if
	xSql = xSql & "			)"

	xSql = xSql & "		FROM G_卸在庫F"
	xSql = xSql & "		WHERE G_卸在庫F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "		  AND G_卸在庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	If Cint(aglngEigyosyoCd) <> -1 Then
		xSql = xSql & "		  AND G_卸在庫F.営業所CD = " & aglngEigyosyoCd
	Else
		xSql = xSql & "		  AND G_卸在庫F.営業所CD = 0"
	End If
	If aglngKigyoCd <> "0" then
	    xSql = xSql & "	      AND G_卸在庫F.企業CD = " & aglngKigyoCd
	End If
	xSql = xSql & "   AND (CASE WHEN G_卸在庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫F.賞味期限 END) >= '" & agstrSyomikigenFrom & "'"
	xSql = xSql & "   AND (CASE WHEN G_卸在庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫F.賞味期限 END) <= '" & agstrSyomikigenTo & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	AND G_卸在庫F.ロット番号 >= '" & agstrLotNoFrom & "'"
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	else
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	end if

	xSql = xSql & "	)"
	'**入庫数
	xSql = xSql & ", 0"
	'**入庫予定数
	xSql = xSql & ", 0"
	'**出庫確定数
	xSql = xSql & ", 0"

	'**出庫予定数
	''''発注締前の発注予定数量を取得
	xSql = xSql & ", (	SELECT"
	if aglZaikoKanriTani = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu	
	end if
	xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND H_発注予定F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "   AND H_発注予定F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								  WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "									AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "									AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
	xSql = xSql & "		  AND H_発注予定F.納品日 < '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "		) + ("
	''発注締前の発注数量を取得
	xSql = xSql & "		SELECT"
	if aglZaikoKanriTani = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
	end if
	xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "		WHERE H_発注F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND H_発注F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "   AND H_発注F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							  WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "								AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "								AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND H_発注F.納品日 < '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "		) + ("
	''発注締済み かつ 出荷未確定の数量を取得
	xSql = xSql & "		SELECT"
	if aglZaikoKanriTani = "0" then		'発注単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
	else													'単価単位
		xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
	end if
	xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "								         WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "									       AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "									       AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 < '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "		)"
	'**出荷可能期限
	xSql = xSql & ", ''"
	'From句
	xSql = xSql & " FROM G_卸在庫入出庫F"
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "    ON G_卸在庫入出庫F.仕入先CD=M_食材在庫情報_卸.業者CD"
	xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD=M_食材在庫情報_卸.業者食材CD"
	If aglngKigyoCd <> "0" Then
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD=M_食材在庫情報_卸.企業CD"
	End If
	'Where句
	xSql = xSql & " WHERE G_卸在庫入出庫F.仕入先CD = " & aglngSiiresakiCd
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND G_卸在庫入出庫F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD = " & aglngKigyoCd
	end if
	xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"

	afInsertRironZaikoWorkSql = xSql

End Function
%>

<%
Function afInsertNyusyukkoMeisaiWorkSql()
'************************************************************************
'*  関数名　　: Function afInsertNyusyukkoMeisaiWorkSql() 
'*  版数　　　: 001
'*  機能概要　: 明細単位表示の場合、指定条件での入出庫明細を取得しInsert
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
Dim xSql	'SQL文

	afInsertNyusyukkoMeisaiWorkSql = ""

	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_入出庫明細"
	xSql = xSql & " (SESSIONID"
	xSql = xSql & ", 作成日時"
	xSql = xSql & ", 業者CD"
	xSql = xSql & ", 営業所CD"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 業者食材CD"
	xSql = xSql & ", 入出庫年月"
	xSql = xSql & ", 賞味期限"
	xSql = xSql & ", ﾛｯﾄ番号"
	xSql = xSql & ", ﾃﾞｰﾀ種別"
	xSql = xSql & ", ﾃﾞｰﾀ区分"
	xSql = xSql & ", 数量"
	xSql = xSql & ", 理論在庫数"
	xSql = xSql & ", 入庫数"
	xSql = xSql & ", 入庫予定数"
	xSql = xSql & ", 出庫確定数"
	xSql = xSql & ", 出庫予定数"
	xSql = xSql & ", 出荷可能期限"
	xSql = xSql & ", 入庫未確定数)"
	'Select句
	xSql = xSql & " SELECT DISTINCT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", " & aglngKigyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", G_卸在庫入出庫F.年月日"
	xSql = xSql & ", G_卸在庫入出庫F.賞味期限"
	xSql = xSql & ", G_卸在庫入出庫F.ロット番号"
	xSql = xSql & ", G_卸在庫入出庫F.ﾃﾞｰﾀ種別"
	xSql = xSql & ", G_卸在庫入出庫F.ﾃﾞｰﾀ区分"
	xSql = xSql & ", SUM(G_卸在庫入出庫F.数量)"
	xSql = xSql & ", 0"
	xSql = xSql & ", CASE WHEN (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='N' OR (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='C' AND SUM(G_卸在庫入出庫F.数量)>=0))"
	xSql = xSql & "				AND G_卸在庫入出庫F.年月日<='" & left(cfSetDatetime(),10) & "' THEN SUM(G_卸在庫入出庫F.数量) ELSE 0 END"
	xSql = xSql & ", CASE WHEN (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='N' OR (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='C' AND SUM(G_卸在庫入出庫F.数量)>=0))"
	xSql = xSql & "				AND G_卸在庫入出庫F.年月日>'" & left(cfSetDatetime(),10) & "' THEN SUM(G_卸在庫入出庫F.数量) ELSE 0 END"
	xSql = xSql & ", CASE WHEN (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='S' OR (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='C' AND SUM(G_卸在庫入出庫F.数量)<0))"
	xSql = xSql & "				AND G_卸在庫入出庫F.年月日<='" & left(cfSetDatetime(),10) & "' THEN SUM(G_卸在庫入出庫F.数量)*(-1) ELSE 0 END"
	xSql = xSql & ", CASE WHEN (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='S' OR (G_卸在庫入出庫F.ﾃﾞｰﾀ種別='C' AND SUM(G_卸在庫入出庫F.数量)<0))"
	xSql = xSql & "				AND G_卸在庫入出庫F.年月日>'" & left(cfSetDatetime(),10) & "' THEN SUM(G_卸在庫入出庫F.数量)*(-1) ELSE 0 END"
	xSql = xSql & ", ''"
	xSql = xSql & ", SUM(G_卸在庫入出庫F.未確定数量)"
	'From句
	xSql = xSql & " FROM ("
	xSql = xSql & "       SELECT 仕入先CD ,業者食材CD ,賞味期限 ,ﾛｯﾄ番号 ,ﾃﾞｰﾀ種別 ,ﾃﾞｰﾀ区分 ,営業所CD ,企業CD ,年月日"
	xSql = xSql & "             ,SUM(ISNULL(数量,0)) AS 数量 ,SUM(ISNULL(未確定数量,0)) AS 未確定数量"
	xSql = xSql & "         FROM ("
	xSql = xSql & "               SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,ﾃﾞｰﾀ種別,ﾃﾞｰﾀ区分,営業所CD,企業CD,年月日,数量,0 AS 未確定数量"
	xSql = xSql & "                 FROM G_卸在庫入出庫F"
	xSql = xSql & "                WHERE 仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "                UNION"
	xSql = xSql & "               SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,ﾃﾞｰﾀ種別,ﾃﾞｰﾀ区分,営業所CD,企業CD,年月日,0 AS 数量,数量 AS 未確定数量"
	xSql = xSql & "                 FROM G_卸在庫入庫予定F"
	xSql = xSql & "                WHERE 仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "                  AND 入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "               ) TBL_入出庫"
	xSql = xSql & "        GROUP BY 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,ﾃﾞｰﾀ種別,ﾃﾞｰﾀ区分,営業所CD,企業CD,年月日"
	xSql = xSql & "      ) G_卸在庫入出庫F"
	'JOIN句
	If aglngKigyoCd = "0" Then
		'食材単位の場合、ﾏｽﾀをｸﾞﾙｰﾋﾟﾝｸﾞしてからJOIN
		xSql = xSql & " INNER JOIN ("
		xSql = xSql & "             SELECT 業者CD,業者食材CD"
		xSql = xSql & "               FROM M_食材在庫情報_卸"
		xSql = xSql & "              WHERE 在庫管理区分1 = 2"
		xSql = xSql & "              GROUP BY 業者CD,業者食材CD"
		xSql = xSql & "            ) M_食材在庫情報_卸"
		xSql = xSql & "    ON G_卸在庫入出庫F.仕入先CD=M_食材在庫情報_卸.業者CD"
		xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD=M_食材在庫情報_卸.業者食材CD"
	Else
		'企業単位の場合
		xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
		xSql = xSql & "    ON G_卸在庫入出庫F.仕入先CD=M_食材在庫情報_卸.業者CD"
		xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD=M_食材在庫情報_卸.業者食材CD"
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD=M_食材在庫情報_卸.企業CD"
	End If
	'Where句
	xSql = xSql & " WHERE G_卸在庫入出庫F.仕入先CD = " & aglngSiiresakiCd
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND G_卸在庫入出庫F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & "   AND G_卸在庫入出庫F.企業CD = " & aglngKigyoCd
	end if
	xSql = xSql & "   AND G_卸在庫入出庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	xSql = xSql & "   AND G_卸在庫入出庫F.年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "   AND G_卸在庫入出庫F.年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "   AND (CASE WHEN 賞味期限='' THEN '9999/99/99' ELSE 賞味期限 END) >= '" & agstrSyomikigenFrom & "'"
	xSql = xSql & "   AND (CASE WHEN 賞味期限='' THEN '9999/99/99' ELSE 賞味期限 END) <= '" & agstrSyomikigenTo & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	AND G_卸在庫入出庫F.ロット番号 >= '" & agstrLotNoFrom & "'"
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫入出庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	else
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫入出庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	end if
	if cstr(agstrNyusyukkoKubun) <> "" and cstr(agstrNyusyukkoKubun) <> "-1" then
		xSql = xSql & "	AND (CASE WHEN G_卸在庫入出庫F.ﾃﾞｰﾀ種別='S' THEN (G_卸在庫入出庫F.ﾃﾞｰﾀ区分+10) ELSE"
		xSql = xSql & "			(CASE WHEN G_卸在庫入出庫F.ﾃﾞｰﾀ種別='C' THEN (G_卸在庫入出庫F.ﾃﾞｰﾀ区分+20) ELSE"
		xSql = xSql & "				 G_卸在庫入出庫F.ﾃﾞｰﾀ区分 END) END) = " & cint(agstrNyusyukkoKubun)	
	end if
	xSql = xSql & "	GROUP BY G_卸在庫入出庫F.年月日, G_卸在庫入出庫F.賞味期限, G_卸在庫入出庫F.ロット番号"
	xSql = xSql & "				, G_卸在庫入出庫F.ﾃﾞｰﾀ種別, G_卸在庫入出庫F.ﾃﾞｰﾀ区分"	

	afInsertNyusyukkoMeisaiWorkSql = xSql

End Function
%>

<%
Function afInsertSyomikigenZaikoWorkSql()
'************************************************************************
'*  関数名　　: Function afInsertSyomikigenZaikoWorkSql() 
'*  機能概要　: 賞味期限単位表示の場合、指定条件での入出庫明細、在庫データを取得しInsert
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*            : Rev 15.3.16  賞味期限単位の理論在庫数が不正になる不具合を修正 by 田坂
'************************************************************************
Dim xSql	'SQL文

	afInsertSyomikigenZaikoWorkSql = ""

	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_入出庫明細"
	xSql = xSql & " (SESSIONID"
	xSql = xSql & ", 作成日時"
	xSql = xSql & ", 業者CD"
	xSql = xSql & ", 営業所CD"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 業者食材CD"
	xSql = xSql & ", 入出庫年月"
	xSql = xSql & ", 賞味期限"
	xSql = xSql & ", ﾛｯﾄ番号"
	xSql = xSql & ", ﾃﾞｰﾀ種別"
	xSql = xSql & ", ﾃﾞｰﾀ区分"
	xSql = xSql & ", 数量"
	xSql = xSql & ", 理論在庫数"
	xSql = xSql & ", 入庫数"
	xSql = xSql & ", 入庫予定数"
	xSql = xSql & ", 出庫確定数"
	xSql = xSql & ", 出庫予定数"
	xSql = xSql & ", 出荷可能期限"
	xSql = xSql & ", 入庫未確定数)"
	'Select句
	xSql = xSql & " SELECT DISTINCT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", " & aglngKigyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", ''"
	xSql = xSql & ", G_卸在庫F.賞味期限"
	xSql = xSql & ", ''"
	xSql = xSql & ", ''"
	xSql = xSql & ", 90"
	xSql = xSql & ", 0"
	xSql = xSql & ", SUM(G_卸在庫F.理論残)"
	xSql = xSql & ", SUM(G_卸在庫F.入庫数)"
	xSql = xSql & ", SUM(G_卸在庫F.入庫数)"
	xSql = xSql & ", SUM(G_卸在庫F.出庫数)*(-1)"
	xSql = xSql & ", SUM(G_卸在庫F.出庫数)*(-1)"
	xSql = xSql & ", CASE WHEN G_卸在庫F.賞味期限='0000/00/00' OR G_卸在庫F.賞味期限='9999/99/99' THEN '9999/99/99'"
	xSql = xSql & "		ELSE CONVERT(VARCHAR,DateAdd(d, -M_食材在庫情報_卸.出荷可能期限, G_卸在庫F.賞味期限),111) END AS 出荷可能期限"
	xSql = xSql & ", 0"
	'From句
	xSql = xSql & "   FROM ("
	xSql = xSql & "        SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,営業所CD,企業CD,入庫数,出庫数,帳残調整数,理論残"
	xSql = xSql & "          FROM G_卸在庫F"
	xSql = xSql & "         UNION ALL"
	xSql = xSql & "        SELECT 仕入先CD,業者食材CD,賞味期限,ﾛｯﾄ番号,営業所CD,企業CD,数量 AS 入庫数,0,0,0"
	xSql = xSql & "          FROM G_卸在庫入庫予定F"
	xSql = xSql & "         WHERE 入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "        ) G_卸在庫F"
	'JOIN句
	If aglngKigyoCd = 0 Then
		'食材単位の場合、ﾏｽﾀをｸﾞﾙｰﾋﾟﾝｸﾞしてからJOIN
		xSql = xSql & " INNER JOIN ("
		xSql = xSql & "             SELECT 業者CD,業者食材CD,MAX(出荷可能期限) AS 出荷可能期限"
		xSql = xSql & "               FROM M_食材在庫情報_卸"
		xSql = xSql & "              WHERE 在庫管理区分1 = 2"
		xSql = xSql & "              GROUP BY 業者CD,業者食材CD"
		xSql = xSql & "            ) M_食材在庫情報_卸"
		xSql = xSql & "    ON G_卸在庫F.仕入先CD=M_食材在庫情報_卸.業者CD"
		xSql = xSql & "   AND G_卸在庫F.業者食材CD=M_食材在庫情報_卸.業者食材CD"
	Else
		'企業単位の場合、そのままJOIN
		xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
		xSql = xSql & "    ON G_卸在庫F.仕入先CD=M_食材在庫情報_卸.業者CD"
		xSql = xSql & "   AND G_卸在庫F.業者食材CD=M_食材在庫情報_卸.業者食材CD"
		xSql = xSql & "   AND G_卸在庫F.企業CD=M_食材在庫情報_卸.企業CD"
	End If
	'Where句
	xSql = xSql & " WHERE G_卸在庫F.仕入先CD = " & aglngSiiresakiCd
	If Cint(aglngEigyosyoCd) <> -1 Then
		xSql = xSql & "   AND G_卸在庫F.営業所CD = " & aglngEigyosyoCd
	Else
		xSql = xSql & "   AND G_卸在庫F.営業所CD = 0"
	End If
	If aglngKigyoCd <> "0" then
	    xSql = xSql & "   AND G_卸在庫F.企業CD = " & aglngKigyoCd
	End If
	
	xSql = xSql & "   AND G_卸在庫F.業者食材CD = '" & agstrSyokuzaiCd & "'"
	xSql = xSql & "   AND (CASE WHEN G_卸在庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫F.賞味期限 END) >= '" & agstrSyomikigenFrom & "'"
	xSql = xSql & "   AND (CASE WHEN G_卸在庫F.賞味期限='' THEN '9999/99/99' ELSE G_卸在庫F.賞味期限 END) <= '" & agstrSyomikigenTo & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	AND G_卸在庫F.ロット番号 >= '" & agstrLotNoFrom & "'"
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	else
		if agstrLotNoTo <> "" then
			xSql = xSql & "	AND G_卸在庫F.ロット番号 <= '" & agstrLotNoTo & "'"
		end if
	end if
	xSql = xSql & "	GROUP BY G_卸在庫F.賞味期限, M_食材在庫情報_卸.出荷可能期限"
	xSql = xSql & " HAVING NOT (SUM(G_卸在庫F.入庫数)=0 AND SUM(G_卸在庫F.出庫数)=0 AND SUM(G_卸在庫F.帳残調整数)=0)"

	afInsertSyomikigenZaikoWorkSql = xSql

End Function
%>

<%
Function afUpdateSyomikigenNyusyukkoSuryoSql(pIndex)
'************************************************************************
'*  関数名　　: Function afUpdateSyomikigenNyusyukkoSuryoSql() 
'*  版数　　　: 001
'*  機能概要　: 賞味期限単位表示の場合、指定条件での入出庫明細、在庫データを取得しUpdate
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴　: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql	'SQL文

	afUpdateSyomikigenNyusyukkoSuryoSql = ""

	xSql = ""
	'Update文
	xSql = xSql & " UPDATE WH_卸在庫照会_入出庫明細 SET"

	'**理論在庫数
	xSql = xSql & " 理論在庫数 = 理論在庫数 - ("
	''G_卸在庫入出庫F 数量
	xSql = xSql & "			SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "			FROM G_卸在庫入出庫F"
	xSql = xSql & "			WHERE G_卸在庫入出庫F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	xSql = xSql & "			  AND G_卸在庫入出庫F.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "			  AND G_卸在庫入出庫F.賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "		  AND G_卸在庫入出庫F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "		  AND G_卸在庫入出庫F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	if agstrLotNoFrom <> "" then
		xSql = xSql & "		  AND G_卸在庫入出庫F.ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "		  AND G_卸在庫入出庫F.ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if	
	xSql = xSql & "			  AND G_卸在庫入出庫F.年月日 >= '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "			)"

	''G_卸在庫入庫予定F 数量
	xSql = xSql & "	      +	("
	xSql = xSql & "	        SELECT ISNULL(SUM(数量),0)"
	xSql = xSql & "	        FROM G_卸在庫入庫予定F"
	xSql = xSql & "	        WHERE G_卸在庫入庫予定F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	xSql = xSql & "	          AND G_卸在庫入庫予定F.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "	          AND G_卸在庫入庫予定F.賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	if agstrLotNoFrom <> "" then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "	      AND G_卸在庫入庫予定F.ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if	
	xSql = xSql & "	          AND G_卸在庫入庫予定F.年月日 < '" & agstrNyusyukkoFrom & "'" 
	xSql = xSql & "           AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "	        )"

	if pIndex = 0 then
		''From日>納品日の出荷確定前ﾃﾞｰﾀを取得
		xSql = xSql & "		  -	("
		''''発注締前の発注予定数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0)"	
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu	
		end if
		xSql = xSql & "		FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
		xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
		xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND H_発注予定F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND H_発注予定F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "								  WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "									AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "									AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND H_発注予定F.発注日 = ''"
		xSql = xSql & "		  AND H_発注予定F.納品日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		) - ("
		''発注締前の発注数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0)"
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
		end if
		xSql = xSql & "		FROM H_発注F INNER JOIN M_業者企業食材 ON "
		xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
		xSql = xSql & "		WHERE H_発注F.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND M_業者企業食材.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND H_発注F.営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND H_発注F.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "							  WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "								AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "								AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
		xSql = xSql & "		  AND H_発注F.納品日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		) - ("
		''発注締済み かつ 出荷未確定の数量を取得
		xSql = xSql & "		SELECT"
		if aglZaikoKanriTani = "0" then		'発注単位
			xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
		else													'単価単位
			xSql = xSql & "		ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"
		end if
		xSql = xSql & "		FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
		xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
		xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
		xSql = xSql & "		  AND S_入出荷予定伝票MF.業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
		if cint(aglngEigyosyoCd) <> -1 then
			xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入先営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
		end if
		if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
			xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
		else
			xSql = xSql & "   AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
			xSql = xSql & "							             WHERE 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
			xSql = xSql & "										   AND 業者食材CD = '"& agvalNyusyukkoDataTbl(3, pIndex) & "'"
			xSql = xSql & "										   AND 在庫管理区分1 = 2)"		
		end if
		xSql = xSql & "		  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
		xSql = xSql & "		  AND S_入出荷予定伝票HF.仕入日 < '" & agstrNyusyukkoFrom & "'" 
		xSql = xSql & "		)"
	end if
	
	'**入庫数
	xSql = xSql & ", 入庫数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'N' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 >= 0))"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if	
	xSql = xSql & "	      AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "	      AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"

	'**入庫予定数
	xSql = xSql & ", 入庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'N' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 >= 0))"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if
	xSql = xSql & "	      AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "		  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"

	'**出庫確定数
	xSql = xSql & ", 出庫確定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if
	xSql = xSql & "	      AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "	      AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"

	'**出庫予定数
	xSql = xSql & ", 出庫予定数 = ("
	xSql = xSql & "		SELECT ISNULL(SUM(数量),0)*(-1) FROM G_卸在庫入出庫F"
	xSql = xSql & "		WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "		  AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "		  AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	xSql = xSql & "		  AND (ﾃﾞｰﾀ種別 = 'S' OR (ﾃﾞｰﾀ種別 = 'C' AND 数量 < 0))"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if
	xSql = xSql & "	      AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "	      AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "		  AND 年月日 > '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "		)"				

	'**入庫未確定数
	xSql = xSql & ", 入庫未確定数 = ("
	xSql = xSql & "	    SELECT ISNULL(SUM(数量),0) FROM G_卸在庫入庫予定F"
	xSql = xSql & "	    WHERE 仕入先CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	if agvalNyusyukkoDataTbl(2, pIndex) <> "0" then
		xSql = xSql & "	  AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	end if
	xSql = xSql & "	      AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & "	      AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"
	if agstrLotNoFrom <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 >= '" & agstrLotNoFrom & "'"
	end if		
	if agstrLotNoTo <> "" then
		xSql = xSql & "   AND ﾛｯﾄ番号 <= '" & agstrLotNoTo & "'"				
	end if	
	xSql = xSql & "       AND 年月日 >= '" & agstrNyusyukkoFrom & "'"
	xSql = xSql & "       AND 年月日 <= '" & agstrNyusyukkoTo & "'"
	xSql = xSql & "       AND 入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "		)"

	'WHERE
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & " AND 業者CD = " & agvalNyusyukkoDataTbl(0, pIndex)
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & " AND 営業所CD = " & agvalNyusyukkoDataTbl(1, pIndex)
	end if
	xSql = xSql & " AND 企業CD = " & agvalNyusyukkoDataTbl(2, pIndex)
	xSql = xSql & " AND 業者食材CD = '" & agvalNyusyukkoDataTbl(3, pIndex) & "'"
	xSql = xSql & " AND 賞味期限 = '" & agvalNyusyukkoDataTbl(5, pIndex) & "'"

	afUpdateSyomikigenNyusyukkoSuryoSql = xSql

End Function
%>

<%
Function afGetSyukkaYoteiDataSql()
'************************************************************************
'*  関数名　　: Function afGetSyukkaYoteiDataSql() 
'*  版数　　　: 001
'*  機能概要　: 明細単位表示の場合、出荷予定数を取得しInsert
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*      　　　: Rev 14.10.30  食材単位管理の場合に管理対象外企業のデータも加味されていたバグ対応  by 土井
'************************************************************************
Dim xSql	'SQL文

	afGetSyukkaYoteiDataSql = ""
	
	xSql = ""
	'Insert文
	xSql = xSql & " INSERT INTO WH_卸在庫照会_出荷予定引当明細("
	xSql = xSql & " SESSIONID, 作成日時, 業者CD, 営業所CD, 業者食材CD"
	xSql = xSql & ", 出荷日, 引当数量, TBLﾌﾗｸﾞ"
	xSql = xSql & " )"
	'-----------------------------------------------------------
	'発注締前の数量を取得（H_発注予定F）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", H_発注予定F.納品日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注予定F.発注予定数量),0) * " & aglngIrisu	
	end if
	xSql = xSql & ", 1"
	xSql = xSql & "	FROM H_発注予定F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注予定F.仕入先CD=M_業者企業食材.業者CD AND H_発注予定F.企業CD=M_業者企業食材.企業CD AND H_発注予定F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "	WHERE H_発注予定F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注予定F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & " AND H_発注予定F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & " AND H_発注予定F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "				  		        WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "								  AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "								  AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	 AND H_発注予定F.発注日 = ''"
	xSql = xSql & "	AND H_発注予定F.納品日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND H_発注予定F.納品日 <= '" & agstrNyusyukkoTo & "'"
	end if
	xSql = xSql & "	GROUP BY H_発注予定F.納品日"

	xSql = xSql & " UNION ALL "

	'-----------------------------------------------------------
	'発注締前の発注数量を取得（H_発注F）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", H_発注F.納品日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0)"
	else
		xSql = xSql & ", ISNULL(SUM(H_発注F.発注数量),0) * " & aglngIrisu
	end if
	xSql = xSql & ", 2"
	xSql = xSql & "	FROM H_発注F INNER JOIN M_業者企業食材 ON "
	xSql = xSql & "			(H_発注F.仕入先CD=M_業者企業食材.業者CD AND H_発注F.企業CD=M_業者企業食材.企業CD AND H_発注F.企業食材CD=M_業者企業食材.企業食材CD)"
	xSql = xSql & "	WHERE H_発注F.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND M_業者企業食材.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND H_発注F.営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & " AND H_発注F.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & " AND H_発注F.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "							WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "							  AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "							  AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	 AND H_発注F.発注締ﾌﾗｸﾞ = 0" 
	xSql = xSql & "	 AND H_発注F.納品日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND H_発注F.納品日 <= '" & agstrNyusyukkoTo & "'"
	end if	
	xSql = xSql & "	GROUP BY H_発注F.納品日"

	xSql = xSql & " UNION ALL "

	'-----------------------------------------------------------
	'発注締済みかつ出荷未確定の数量を取得（S_入出荷予定伝票）
	'-----------------------------------------------------------
	xSql = xSql & "	SELECT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", S_入出荷予定伝票HF.仕入日"
	if aglZaikoKanriTani = "0" then
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0) / " & aglngIrisu
	else
		xSql = xSql & ", ISNULL(SUM(S_入出荷予定伝票MF.仕入数量),0)"	
	end if
	xSql = xSql & ", 3"
	xSql = xSql & "	FROM S_入出荷予定伝票HF INNER JOIN S_入出荷予定伝票MF ON "
	xSql = xSql & "			(S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
	xSql = xSql & "	WHERE S_入出荷予定伝票HF.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & "	  AND S_入出荷予定伝票MF.業者食材CD = '" & agstrSyokuzaiCd & "'"
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "	  AND S_入出荷予定伝票HF.仕入先営業所CD = " & aglngEigyosyoCd
	end if
	if aglngKigyoCd <> "0" then
		xSql = xSql & " AND S_入出荷予定伝票MF.企業CD = " & aglngKigyoCd
	else
		xSql = xSql & " AND S_入出荷予定伝票MF.企業CD IN (SELECT 企業CD FROM M_食材在庫情報_卸" 		
		xSql = xSql & "						 		       WHERE 業者CD = " & aglngSiiresakiCd
		xSql = xSql & "									     AND 業者食材CD = '"& agstrSyokuzaiCd & "'"
		xSql = xSql & "									     AND 在庫管理区分1 = 2)"		
	end if
	xSql = xSql & "	  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0" 
	xSql = xSql & "	AND S_入出荷予定伝票HF.仕入日 >= '" & agstrNyusyukkoFrom & "'" 
	if agstrNyusyukkoTo <> "" then
		xSql = xSql & "	AND S_入出荷予定伝票HF.仕入日 <= '" & agstrNyusyukkoTo & "'"
	end if	
	xSql = xSql & "	GROUP BY S_入出荷予定伝票HF.仕入日"
	
	afGetSyukkaYoteiDataSql = xSql

End Function
%>

<%
Function afInsertSyukkaYoteiSql()
'************************************************************************
'*  関数名　　: Function afInsertSyukkaYoteiSql() 
'*  版数　　　: 001
'*  機能概要　: 明細単位表示の場合、出荷予定数を取得しInsert
'*  引数　　　: 無し
'*  戻り値　　: SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afInsertSyukkaYoteiSql = ""

	xSql = ""
	'Insert句
	xSql = xSql & " INSERT INTO WH_卸在庫照会_入出庫明細"
	xSql = xSql & " (SESSIONID"
	xSql = xSql & ", 作成日時"
	xSql = xSql & ", 業者CD"
	xSql = xSql & ", 営業所CD"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 業者食材CD"
	xSql = xSql & ", 入出庫年月"
	xSql = xSql & ", 賞味期限"
	xSql = xSql & ", ﾛｯﾄ番号"
	xSql = xSql & ", ﾃﾞｰﾀ種別"
	xSql = xSql & ", ﾃﾞｰﾀ区分"
	xSql = xSql & ", 数量"
	xSql = xSql & ", 理論在庫数"
	xSql = xSql & ", 入庫数"
	xSql = xSql & ", 入庫予定数"
	xSql = xSql & ", 出庫確定数"
	xSql = xSql & ", 出庫予定数"
	xSql = xSql & ", 出荷可能期限)"
	'Select句
	xSql = xSql & " SELECT DISTINCT '" & agstrSessionID & "'"
	xSql = xSql & ", '" & agstrDateTime & "'"
	xSql = xSql & ", " & aglngSiiresakiCd
	xSql = xSql & ", " & aglngEigyosyoCd
	xSql = xSql & ", " & aglngKigyoCd
	xSql = xSql & ", '" & agstrSyokuzaiCd & "'"
	xSql = xSql & ", 出荷日"
	xSql = xSql & ", ''"
	xSql = xSql & ", ''"
	xSql = xSql & ", 'S'"
	xSql = xSql & ", 30"
	xSql = xSql & ", 0"
	xSql = xSql & ", 0"
	xSql = xSql & ", 0"
	xSql = xSql & ", 0"
	xSql = xSql & ", 0"
	xSql = xSql & ", SUM(引当数量)"		
	xSql = xSql & ", ''"
	xSql = xSql & " FROM WH_卸在庫照会_出荷予定引当明細"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "   AND 業者CD = " & aglngSiiresakiCd
	if cint(aglngEigyosyoCd) <> -1 then
		xSql = xSql & "   AND 営業所CD = " & aglngEigyosyoCd
	end if
	xSql = xSql & "   AND 業者食材CD = '" & agstrSyokuzaiCd & "'"	
	xSql = xSql & " GROUP BY 出荷日"
	xSql = xSql & " ORDER BY 出荷日"

	afInsertSyukkaYoteiSql = xSql

End Function
%>
