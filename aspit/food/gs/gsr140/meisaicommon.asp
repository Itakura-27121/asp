<%
'************************************************************************
'*  ファイル名　  : meisaicommon.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通ASP
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/21 Ver 10.3.21 新規作成 by M.Iiduka
'*                : Rev 15.7.8 伝票番号指定時に調整伝票が出力対象となる不具合対応 by 高木
'*                : Rev 18.11.12 【保守対応】返品_納品明細書　タイムアウトエラー対応(help-3391) by tamura
'************************************************************************
%>

<%
function afWorkInsertSql(xDenpyoKbn,xPhase,xCommonSql)
'************************************************************************
'*  関数名　　: function afWorkInsertSql() 
'*  版数　　　: 001
'*  機能概要　: ワーク作成共通SQL
'*  引数　　　: xDenpyoKbn      ：伝票区分(0:発注分 1:新規 2:返品 9:全て)
'*      　　　: xPhase          ：フェーズ(1:発行 2:再発行)
'*      　　　: (戻)xCommonSql  ：SQL文
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/21 Ver 10.3.21 新規作成 by M.Iiduka
'*            : Rev 15.7.8 伝票番号指定時に調整伝票が出力対象となる不具合対応 by 高木
'*            : Rev 18.11.12 【保守対応】返品_納品明細書　タイムアウトエラー対応(help-3391) by tamura
'************************************************************************

	afWorkInsertSql = false

	'ワーク削除
	xCommonSql = "DELETE FROM SVJ_売上伝票"
	xCommonSql = xCommonSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xCommonSql = xCommonSql & "   AND 作成日時='" & apstrSysDate & "'"
	objConn.execute xCommonSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afWorkInsertSql(meisaicommon.asp):" & Err.Description & "【SQL】" & xCommonSql, "Error", "gjr080")
		exit function
	end if

    xCommonSql = "INSERT INTO SVJ_売上伝票(SESSIONID,作成日時,企業CD,企業名,"
    xCommonSql = xCommonSql & "店舗CD,店舗名,部門CD,部門名称,伝票番号,伝票区分,仕入先CD,仕入先名,営業所CD,営業所名,"
    xCommonSql = xCommonSql & "売上日,発注日,納品日,行番号,企業食材CD,企業食材名,業者食材CD,業者食材名,規格,"
    xCommonSql = xCommonSql & "入数,発注数量,発注単位,単位,出荷数,店舗単価,店舗金額,伝票判定区分,伝票符号,税出力区分,"
    xCommonSql = xCommonSql & "外税対象金額,伝票消費税,伝票合計金額,伝票金額,選択ﾌﾗｸﾞ"
    xCommonSql = xCommonSql & ") "
    xCommonSql = xCommonSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "',S_仕入伝票HF.企業CD AS 企業CD,"
    xCommonSql = xCommonSql & "M_企業.企業名称 AS 企業名称,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.店舗CD AS 店舗CD,M_店舗.店舗名称 AS 店舗名称,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.部門CD AS 部門CD,M_部門.部門名称 AS 部門名称,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.企業伝票番号 AS 伝票番号,S_仕入伝票HF.伝票区分 AS 伝票区分,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.仕入先CD AS 仕入先CD,M_仕入先.仕入先名称 AS 仕入先名称,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.仕入先営業所CD AS 営業所CD,M_仕入先営業所.営業所名称 AS 営業所名,"
    xCommonSql = xCommonSql & "S_仕入伝票HF.精算仕入日 AS 売上日,S_仕入伝票HF.発注日 AS 発注日,S_仕入伝票HF.仕入日 AS 納品日,"
    xCommonSql = xCommonSql & "S_仕入伝票MF.行番号 AS 行番号,S_仕入伝票MF.企業食材CD,VM_企業店舗食材.企業食材名称,"    
	xCommonSql = xCommonSql & "(CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新業者食材CD ELSE VM_企業店舗食材.業者食材CD END),"
	xCommonSql = xCommonSql & "(CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新業者食材名称 ELSE VM_企業店舗食材.業者食材名称 END),"
	xCommonSql = xCommonSql & "(CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新規格 ELSE VM_企業店舗食材.規格 END),"	
	xCommonSql = xCommonSql & "(CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新発注入数 ELSE VM_企業店舗食材.発注入数 END),"
	xCommonSql = xCommonSql & "S_仕入伝票MF.発注数量,"
	xCommonSql = xCommonSql & "(select 単位名称 from M_単位 where 単位CD="
	xCommonSql = xCommonSql & "     (CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新発注単位 ELSE VM_企業店舗食材.発注単位 END)),"
	xCommonSql = xCommonSql & "(select 単位名称 from M_単位 where 単位CD="
	xCommonSql = xCommonSql & "     (CASE WHEN S_仕入伝票HF.仕入日 >= VM_企業店舗食材.新仕入先開始日 "
	xCommonSql = xCommonSql & "      THEN VM_企業店舗食材.新単価単位 ELSE VM_企業店舗食材.単価単位 END)),"
    xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票MF.仕入数量 ELSE S_仕入伝票MF.仕入数量 END,"
    xCommonSql = xCommonSql & "S_仕入伝票MF.店舗仕入単価,"
    xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票MF.店舗仕入金額 ELSE S_仕入伝票MF.店舗仕入金額 END,"
	xCommonSql = xCommonSql & "0 AS 伝票判定区分,CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -1 ELSE 1 END,M_企業仕入先.消費税計算区分,"
	xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票外税対象金額 ELSE S_仕入伝票HF.店舗伝票外税対象金額 END,"
	xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票外税消費税金額 ELSE S_仕入伝票HF.店舗伝票外税消費税金額 END,"
	xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.店舗伝票合計金額 ELSE S_仕入伝票HF.店舗伝票合計金額 END,"
	xCommonSql = xCommonSql & "CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票HF.伝票合計金額 ELSE S_仕入伝票HF.伝票合計金額 END,"
    If xPhase = 1 Then
        xCommonSql = xCommonSql & "1 AS 選択ﾌﾗｸﾞ "
    Else
        xCommonSql = xCommonSql & "0 AS 選択ﾌﾗｸﾞ "
    End If
    xCommonSql = xCommonSql & "FROM S_仕入伝票HF LEFT JOIN S_仕入伝票MF ON (S_仕入伝票HF.企業CD=S_仕入伝票MF.企業CD "
    xCommonSql = xCommonSql & "AND S_仕入伝票HF.企業伝票番号=S_仕入伝票MF.企業伝票番号) "
    xCommonSql = xCommonSql & "INNER JOIN M_企業 ON (S_仕入伝票HF.企業CD=M_企業.企業CD) "
    xCommonSql = xCommonSql & "INNER JOIN M_店舗 ON (S_仕入伝票HF.企業CD=M_店舗.企業CD AND S_仕入伝票HF.店舗CD=M_店舗.店舗CD) "
    xCommonSql = xCommonSql & "LEFT JOIN M_部門 ON (S_仕入伝票HF.企業CD=M_部門.企業CD AND S_仕入伝票HF.店舗CD=M_部門.店舗CD AND S_仕入伝票HF.部門CD=M_部門.部門CD) "
    xCommonSql = xCommonSql & "INNER JOIN M_企業仕入先 ON (S_仕入伝票HF.企業CD=M_企業仕入先.企業CD AND S_仕入伝票HF.仕入先CD=M_企業仕入先.仕入先CD) "
    xCommonSql = xCommonSql & "INNER JOIN M_仕入先 ON (S_仕入伝票HF.仕入先CD=M_仕入先.仕入先CD) "
    xCommonSql = xCommonSql & "LEFT JOIN M_仕入先営業所 ON (S_仕入伝票HF.仕入先CD=M_仕入先営業所.仕入先CD AND S_仕入伝票HF.仕入先営業所CD=M_仕入先営業所.営業所CD) "
	xCommonSql = xCommonSql & "LEFT LOOP JOIN VM_企業店舗食材 ON (S_仕入伝票HF.企業CD=VM_企業店舗食材.企業CD AND S_仕入伝票HF.店舗CD=VM_企業店舗食材.店舗CD AND S_仕入伝票MF.企業食材CD=VM_企業店舗食材.企業食材CD) "
	xCommonSql = xCommonSql & "WHERE S_仕入伝票HF.企業CD=" & aplngKigyoCd 
	if Trim(aplngDenpyoNo)<>"" then			'伝票番号指定時
		xCommonSql = xCommonSql & " AND S_仕入伝票HF.企業伝票番号=" & aplngDenpyoNo
		xCommonSql = xCommonSql & " AND S_仕入伝票HF.伝票区分<>2"
	else
		if aplngTenpoCd <> "NOSELECT" then
		'店舗選択有り or 店舗起動時
			xCommonSql = xCommonSql & " AND S_仕入伝票HF.店舗CD = " & aplngTenpoCd
		end if
		if aplngShiiresakiCd <> "NOSELECT" then
		'仕入先選択有り
			xCommonSql = xCommonSql & " AND S_仕入伝票HF.仕入先CD = " & aplngShiiresakiCd
		end if
		xCommonSql = xCommonSql &   " AND S_仕入伝票HF.精算仕入日 BETWEEN '" & apstrSearchDayFrom & "' AND '" & apstrSearchDayTo & "'" 
		
		select case CStr(xDenpyoKbn)
		case "0"
			xCommonSql = xCommonSql &   " AND S_仕入伝票HF.伝票区分=0 AND S_仕入伝票HF.発注日<>''"
		case "1"
			xCommonSql = xCommonSql &   " AND S_仕入伝票HF.伝票区分=0 AND S_仕入伝票HF.発注日=''"
		case "2"
			xCommonSql = xCommonSql &   " AND S_仕入伝票HF.伝票区分=1"
		case else
			xCommonSql = xCommonSql &   " AND S_仕入伝票HF.伝票区分<>2"
		end select
	end if
    
	if xPhase = 1 and CStr(Request("hidPageSetFlg")) <> "1" then     'ｺﾏﾝﾄﾞﾎﾞﾀﾝより発行区分を変更
	    xCommonSql = xCommonSql & " AND S_仕入伝票HF.伝票発行区分=0"
	else
	    xCommonSql = xCommonSql & " AND S_仕入伝票HF.伝票発行区分=1"
	end if
    
    afWorkInsertSql = true
	
End function
%>
