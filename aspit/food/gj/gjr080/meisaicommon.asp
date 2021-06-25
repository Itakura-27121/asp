<!-- meisaicommon.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisaicommon.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通ASP
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/20 Ver 10.3.20 新規作成 by M.Iiduka
'************************************************************************
%>

<%
Function afWorkInsertSql(xOutputflg,xShutsuryokuKbn,xKbn,xPhase,xKidouFlg,xShiireCd,xCommonSql)
'************************************************************************
'*  関数名　　: function afWorkInsertSql() 
'*  版数　　　: 001
'*  機能概要　: ワーク作成共通SQL
'*  引数　　　: xOutputflg      ：出力ﾌﾗｸﾞ(1:FCｵｰﾅｰ企業名優先)
'*      　　　: xShutsuryokuKbn ：出力区分(0:確定分のみ 1:全て)
'*      　　　: xKbn            ：発注区分(3:FAX,4:未参加)
'*      　　　: xPhase          ：フェーズ(1:発行 2:再発行)
'*      　　　: xKidouFlg       ：起動ﾌﾗｸﾞ(0:仕入先(gjr080) 9:企業(gjr089))
'*      　　　: xShiireCd       ：対象仕入先CD(企業ﾛｸﾞｲﾝ時のみ使用)
'*      　　　: (戻)xCommonSql  ：SQL文
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/20 Ver 10.3.20 新規作成 by M.Iiduka
'*  　　　　　: 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*            : 2011/09/14 Rev 11.9.14 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*		　　  : Rev 13.2.4 納品先名の追加（広島駅弁対応）、WITH (NOLOCK)追加 by 高木
'*		　　  : Rev 21.6.25 【保守対応】No.257 企業側納品明細書タイムアウト対応(help-6834) by tamura
'************************************************************************
Dim xCommonSql_sub

	afWorkInsertSql = False

    xCommonSql = "INSERT INTO SVJ_売上伝票(SESSIONID,作成日時,企業CD,企業名,FCｵｰﾅｰ企業優先ﾌﾗｸﾞ,FCｵｰﾅｰ企業CD,FCｵｰﾅｰ企業名,"
    xCommonSql = xCommonSql & "店舗CD,店舗名,部門CD,部門名称,伝票番号,伝票区分,仕入先CD,仕入先名,営業所CD,営業所名,"
    xCommonSql = xCommonSql & "売上日,発注日,納品日,行番号,企業食材CD,企業食材名,業者食材CD,業者食材名,規格,"
    xCommonSql = xCommonSql & "入数,発注数量,発注単位,単位,出荷数,店舗単価,店舗金額,伝票判定区分,伝票符号,税出力区分,"
' --- upd sta Rev 11.9.14 ---
    'xCommonSql = xCommonSql & "外税対象金額,伝票消費税,伝票合計金額,伝票金額,選択ﾌﾗｸﾞ"
    xCommonSql = xCommonSql & "外税対象金額,伝票消費税,伝票合計金額,伝票金額,選択ﾌﾗｸﾞ,店舗仕入単価設定区分"
' --- upd end Rev 11.9.14 ---
	'-- 納品先情報（CD、名称、住所）
    xCommonSql = xCommonSql & ",納品先CD, 納品先名称, 納品先住所"

    xCommonSql = xCommonSql & ") "
    
        'FAX/不参加
        xCommonSql_sub = xCommonSql_sub & "SELECT "
        xCommonSql_sub = xCommonSql_sub & " '" & apstrSessionID & "'"
        xCommonSql_sub = xCommonSql_sub & ",'" & apstrSysDate & "'"
        xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.企業CD AS 企業CD"
        xCommonSql_sub = xCommonSql_sub & ",M_企業.企業名称 AS 企業名称"
		If xOutputflg = "1" Then
			xCommonSql_sub = xCommonSql_sub & ",1"		'FCｵｰﾅｰ企業名優先
		Else
			xCommonSql_sub = xCommonSql_sub & ",0"		'FCｵｰﾅｰ企業名優先
		End If
		xCommonSql_sub = xCommonSql_sub & ",M_店舗.FCｵｰﾅｰ企業CD"
		xCommonSql_sub = xCommonSql_sub & ",M_FC企業.企業名称"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.店舗CD AS 店舗CD"
		xCommonSql_sub = xCommonSql_sub & ",M_店舗.店舗名称 AS 店舗名称"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.部門CD AS 部門CD"
		xCommonSql_sub = xCommonSql_sub & ",M_部門.部門名称 AS 部門名称"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.企業伝票番号 AS 伝票番号"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.伝票区分 AS 伝票区分"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.仕入先CD AS 仕入先CD"
		xCommonSql_sub = xCommonSql_sub & ",M_仕入先.仕入先名称 AS 仕入先名称"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.仕入先営業所CD AS 営業所CD"
		xCommonSql_sub = xCommonSql_sub & ",M_仕入先営業所.営業所名称 AS 営業所名"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.精算仕入日 AS 売上日"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.発注日 AS 発注日"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票HF.仕入日 AS 納品日"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票MF.行番号 AS 行番号"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票MF.企業食材CD"
		xCommonSql_sub = xCommonSql_sub & ",M_企業食材.企業食材名称"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票MF.業者食材CD"
		xCommonSql_sub = xCommonSql_sub & ",M_業者企業食材.業者食材名称"
		xCommonSql_sub = xCommonSql_sub & ",M_業者企業食材.規格"
		xCommonSql_sub = xCommonSql_sub & ",M_業者企業食材.発注入数"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票MF.発注数量"
		xCommonSql_sub = xCommonSql_sub & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.発注単位)"
		xCommonSql_sub = xCommonSql_sub & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.単価単位)"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票MF.出荷数量 ELSE S_入出荷予定伝票MF.出荷数量 END"
		xCommonSql_sub = xCommonSql_sub & ",S_入出荷予定伝票MF.店舗仕入単価"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票MF.店舗仕入金額 ELSE S_入出荷予定伝票MF.店舗仕入金額 END"
		If CInt(xKbn) > 2 Then
		    'FAX/不参加
			xCommonSql_sub = xCommonSql_sub & ",1 AS 伝票判定区分"
		Else
			'Web/WebDat/FTP発注
			xCommonSql_sub = xCommonSql_sub & ",0 AS 伝票判定区分"
		End If
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END,M_企業仕入先.消費税計算区分"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票HF.店舗伝票外税対象金額 ELSE S_入出荷予定伝票HF.店舗伝票外税対象金額 END"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票HF.店舗伝票外税消費税金額 ELSE S_入出荷予定伝票HF.店舗伝票外税消費税金額 END"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票HF.店舗伝票合計金額 ELSE S_入出荷予定伝票HF.店舗伝票合計金額 END"
		xCommonSql_sub = xCommonSql_sub & ",CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -S_入出荷予定伝票HF.伝票合計金額 ELSE S_入出荷予定伝票HF.伝票合計金額 END"
		If xPhase = 1 Then
            xCommonSql_sub = xCommonSql_sub & ",1 AS 選択ﾌﾗｸﾞ"
        Else
            xCommonSql_sub = xCommonSql_sub & ",0 AS 選択ﾌﾗｸﾞ"
        End If
        
' --- add sta Rev 11.9.14 ---
		xCommonSql_sub = xCommonSql_sub & ",M_企業仕入先.店舗仕入単価設定区分"
' --- add end Rev 11.9.14 ---

	'-- 納品先情報（CD、名称、住所）
		xCommonSql_sub = xCommonSql_sub & "   , CASE "
		xCommonSql_sub = xCommonSql_sub & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql_sub = xCommonSql_sub & "     THEN M_納品先.納品先CD "
		xCommonSql_sub = xCommonSql_sub & "     ELSE '' "
		xCommonSql_sub = xCommonSql_sub & "     END 納品先CD "
		xCommonSql_sub = xCommonSql_sub & "   , CASE "
		xCommonSql_sub = xCommonSql_sub & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql_sub = xCommonSql_sub & "     THEN M_納品先.納品先名称 "
		xCommonSql_sub = xCommonSql_sub & "     ELSE '' "
		xCommonSql_sub = xCommonSql_sub & "     END 納品先名称 "
		xCommonSql_sub = xCommonSql_sub & "   , CASE "
		xCommonSql_sub = xCommonSql_sub & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql_sub = xCommonSql_sub & "     THEN M_納品先.納品先住所 "
		xCommonSql_sub = xCommonSql_sub & "     ELSE '' "
		xCommonSql_sub = xCommonSql_sub & "     END 納品先住所 "
        
        'FROM
        xCommonSql_sub = xCommonSql_sub & "  FROM S_入出荷予定伝票HF WITH (NOLOCK)"
        'JOIN
        xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN S_入出荷予定伝票MF WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=S_入出荷予定伝票MF.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.企業伝票番号=S_入出荷予定伝票MF.企業伝票番号)"
        xCommonSql_sub = xCommonSql_sub & " INNER JOIN M_企業 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=M_企業.企業CD)"
        xCommonSql_sub = xCommonSql_sub & " INNER JOIN M_店舗 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=M_店舗.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.店舗CD=M_店舗.店舗CD)"
		xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN M_企業 M_FC企業 WITH (NOLOCK)"
		xCommonSql_sub = xCommonSql_sub & "    ON (M_店舗.FCｵｰﾅｰ企業CD = M_FC企業.企業CD)"
        xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN M_部門 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=M_部門.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.店舗CD=M_部門.店舗CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.部門CD=M_部門.部門CD)"
        xCommonSql_sub = xCommonSql_sub & " INNER JOIN M_企業仕入先 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=M_企業仕入先.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.仕入先CD=M_企業仕入先.仕入先CD)"
        xCommonSql_sub = xCommonSql_sub & " INNER JOIN M_仕入先 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.仕入先CD=M_仕入先.仕入先CD)"
        xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN M_仕入先営業所 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.仕入先CD=M_仕入先営業所.仕入先CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.仕入先営業所CD=M_仕入先営業所.営業所CD)"
        xCommonSql_sub = xCommonSql_sub & " INNER JOIN M_企業食材 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票MF.企業CD=M_企業食材.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票MF.企業食材CD=M_企業食材.企業食材CD)"
        xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN M_業者企業食材 WITH (NOLOCK)"
        xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.仕入先CD=M_業者企業食材.業者CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票MF.業者食材CD=M_業者企業食材.業者食材CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票MF.企業CD=M_業者企業食材.企業CD"
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票MF.企業食材CD=M_業者企業食材.企業食材CD)"
        If Cint(xKidouFlg) = 9 Then
			'企業ﾛｸﾞｲﾝ時
			xCommonSql_sub = xCommonSql_sub & " INNER JOIN (SELECT S_入出荷予定伝票MF.企業CD"
			xCommonSql_sub = xCommonSql_sub & "                   ,S_入出荷予定伝票MF.企業伝票番号"
			xCommonSql_sub = xCommonSql_sub & "               FROM S_入出荷予定伝票MF WITH (NOLOCK)"
			xCommonSql_sub = xCommonSql_sub & "              INNER HASH JOIN M_食材在庫情報_卸 WITH (NOLOCK)"
			xCommonSql_sub = xCommonSql_sub & "                 ON S_入出荷予定伝票MF.企業CD = M_食材在庫情報_卸.企業CD"
			xCommonSql_sub = xCommonSql_sub & "                AND S_入出荷予定伝票MF.業者食材CD = M_食材在庫情報_卸.業者食材CD"
			xCommonSql_sub = xCommonSql_sub & "                AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
			xCommonSql_sub = xCommonSql_sub & "              WHERE S_入出荷予定伝票MF.企業CD = " & apintKigyoCd
			xCommonSql_sub = xCommonSql_sub & "              GROUP BY S_入出荷予定伝票MF.企業CD"
			xCommonSql_sub = xCommonSql_sub & "                      ,S_入出荷予定伝票MF.企業伝票番号) TBL_食材在庫情報_卸"
			xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=TBL_食材在庫情報_卸.企業CD"
			xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.企業伝票番号=TBL_食材在庫情報_卸.企業伝票番号)"
			xCommonSql_sub = xCommonSql_sub & "  LEFT JOIN S_倉庫伝票F WITH (NOLOCK)"
			xCommonSql_sub = xCommonSql_sub & "    ON (S_入出荷予定伝票HF.企業CD=S_倉庫伝票F.企業CD"
			xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.企業伝票番号=S_倉庫伝票F.企業伝票番号)"
        End If
	'-- 納品先情報取得
		xCommonSql_sub = xCommonSql_sub & "   LEFT JOIN M_発注基本 WITH (NOLOCK) "
		xCommonSql_sub = xCommonSql_sub & "     ON S_入出荷予定伝票HF.企業CD = M_発注基本.企業CD  "
		xCommonSql_sub = xCommonSql_sub & "   LEFT JOIN M_納品先部門関連付け WITH (NOLOCK) "
		xCommonSql_sub = xCommonSql_sub & "     ON S_入出荷予定伝票HF.企業CD = M_納品先部門関連付け.企業CD  "
		xCommonSql_sub = xCommonSql_sub & "     AND S_入出荷予定伝票HF.店舗CD = M_納品先部門関連付け.店舗CD  "
		xCommonSql_sub = xCommonSql_sub & "     AND S_入出荷予定伝票HF.部門CD = M_納品先部門関連付け.部門CD  "
		xCommonSql_sub = xCommonSql_sub & "   LEFT JOIN M_納品先 WITH (NOLOCK) "
		xCommonSql_sub = xCommonSql_sub & "     ON M_納品先部門関連付け.企業CD = M_納品先.企業CD  "
		xCommonSql_sub = xCommonSql_sub & "     AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD  "
        
        'WHERE
		If Cint(xKidouFlg) = 0 Then
			'仕入先ﾛｸﾞｲﾝ時
			xCommonSql_sub = xCommonSql_sub & " WHERE S_入出荷予定伝票HF.仕入先CD=" & apintGyoshaCd
			xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd
			If apintSelKigyoCd <> "NOSELECT" Then  '企業選択有り
			    xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.企業CD = " & apintSelKigyoCd
			End If
			If apintSelKamokuCd <> "NOSELECT" Then	'選択科目有り
				xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.科目CD = " & apintSelKamokuCd
			End If
			If xPhase = 1 Then     'ｺﾏﾝﾄﾞﾎﾞﾀﾝより発行区分を変更
			    xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.伝票発行区分=0"
			Else
			    xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.伝票発行区分=1"
			End If
        Else
			'企業ﾛｸﾞｲﾝ時
			xCommonSql_sub = xCommonSql_sub & " WHERE S_入出荷予定伝票HF.企業CD=" & apintKigyoCd
		    xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.仕入先CD = " & xShiireCd
			If xPhase = 1 Then     'ｺﾏﾝﾄﾞﾎﾞﾀﾝより発行区分を変更
			    xCommonSql_sub = xCommonSql_sub & "   AND ISNULL(S_倉庫伝票F.伝票発行区分,0)=0"
			Else
			    xCommonSql_sub = xCommonSql_sub & "   AND ISNULL(S_倉庫伝票F.伝票発行区分,0)=1"
			End If
		End If
		'WHERE共通
        If apintSelTenpoCd <> "NOSELECT" Then  '店舗選択有り
            xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.店舗CD=" & apintSelTenpoCd
        End If
        xCommonSql_sub = xCommonSql_sub & "   AND S_入出荷予定伝票HF.精算仕入日 BETWEEN '" & apstrShukkabiF & "' AND '" & apstrShukkabiT & "'"
        
    If CInt(xKbn) > 2 Then
        'FAX/不参加
		xCommonSql = xCommonSql & xCommonSql_sub
		xCommonSql = xCommonSql & "   AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=1"
    Else
        'Web/WebDat/FTP発注
        xCommonSql = xCommonSql & " SELECT "
        xCommonSql = xCommonSql & " '" & apstrSessionID & "'"
        xCommonSql = xCommonSql & ",'" & apstrSysDate & "'"
        xCommonSql = xCommonSql & ",S_売上伝票HF.企業CD AS 企業CD"
        xCommonSql = xCommonSql & ",M_企業.企業名称 AS 企業名称"
		If xOutputflg = "1" Then
			xCommonSql = xCommonSql & ",1"		'FCｵｰﾅｰ企業名優先
		Else
			xCommonSql = xCommonSql & ",0"		'FCｵｰﾅｰ企業名優先
		End If
		xCommonSql = xCommonSql & ",M_店舗.FCｵｰﾅｰ企業CD"
		xCommonSql = xCommonSql & ",M_FC企業.企業名称"
		xCommonSql = xCommonSql & ",S_売上伝票HF.店舗CD AS 店舗CD"
		xCommonSql = xCommonSql & ",M_店舗.店舗名称 AS 店舗名称"
		xCommonSql = xCommonSql & ",S_売上伝票HF.部門CD AS 部門CD"
		xCommonSql = xCommonSql & ",M_部門.部門名称 AS 部門名称"
		xCommonSql = xCommonSql & ",S_売上伝票HF.企業伝票番号 AS 伝票番号"
		xCommonSql = xCommonSql & ",S_売上伝票HF.伝票区分 AS 伝票区分"
		xCommonSql = xCommonSql & ",S_売上伝票HF.仕入先CD AS 仕入先CD"
		xCommonSql = xCommonSql & ",M_仕入先.仕入先名称 AS 仕入先名称"
		xCommonSql = xCommonSql & ",S_売上伝票HF.仕入先営業所CD AS 営業所CD"
		xCommonSql = xCommonSql & ",M_仕入先営業所.営業所名称 AS 営業所名"
		xCommonSql = xCommonSql & ",S_売上伝票HF.売上日 AS 売上日"
		xCommonSql = xCommonSql & ",S_売上伝票HF.発注日 AS 発注日"
		xCommonSql = xCommonSql & ",S_売上伝票HF.出荷日 AS 納品日"
		xCommonSql = xCommonSql & ",S_売上伝票MF.行番号 AS 行番号"
		xCommonSql = xCommonSql & ",S_売上伝票MF.企業食材CD"
		xCommonSql = xCommonSql & ",M_企業食材.企業食材名称"
		xCommonSql = xCommonSql & ",S_売上伝票MF.業者食材CD"
		xCommonSql = xCommonSql & ",M_業者企業食材.業者食材名称"
		xCommonSql = xCommonSql & ",M_業者企業食材.規格"
		xCommonSql = xCommonSql & ",M_業者企業食材.発注入数"
		xCommonSql = xCommonSql & ",S_売上伝票MF.発注数量"
		xCommonSql = xCommonSql & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.発注単位)"
		xCommonSql = xCommonSql & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.単価単位)"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票MF.出荷数量 ELSE S_売上伝票MF.出荷数量 END"
		xCommonSql = xCommonSql & ",S_売上伝票MF.店舗売上単価"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票MF.店舗売上金額 ELSE S_売上伝票MF.店舗売上金額 END"
		xCommonSql = xCommonSql & ",0 AS 伝票判定区分"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -1 ELSE 1 END,M_企業仕入先.消費税計算区分"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票HF.店舗伝票外税対象金額 ELSE S_売上伝票HF.店舗伝票外税対象金額 END"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票HF.店舗伝票外税消費税金額 ELSE S_売上伝票HF.店舗伝票外税消費税金額 END"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票HF.店舗伝票合計金額 ELSE S_売上伝票HF.店舗伝票合計金額 END"
		xCommonSql = xCommonSql & ",CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票HF.伝票合計金額 ELSE S_売上伝票HF.伝票合計金額 END"
        If xPhase = 1 Then
            xCommonSql = xCommonSql & ",1 AS 選択ﾌﾗｸﾞ"
        Else
            xCommonSql = xCommonSql & ",0 AS 選択ﾌﾗｸﾞ"
        End If
        
' --- add sta Rev 11.9.14 ---
		xCommonSql = xCommonSql & ",M_企業仕入先.店舗仕入単価設定区分"
' --- add end Rev 11.9.14 ---

	'-- 納品先情報（CD、名称、住所）
		xCommonSql = xCommonSql & "   , CASE "
		xCommonSql = xCommonSql & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql = xCommonSql & "     THEN M_納品先.納品先CD "
		xCommonSql = xCommonSql & "     ELSE '' "
		xCommonSql = xCommonSql & "     END 納品先CD "
		xCommonSql = xCommonSql & "   , CASE "
		xCommonSql = xCommonSql & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql = xCommonSql & "     THEN M_納品先.納品先名称 "
		xCommonSql = xCommonSql & "     ELSE '' "
		xCommonSql = xCommonSql & "     END 納品先名称 "
		xCommonSql = xCommonSql & "   , CASE "
		xCommonSql = xCommonSql & "     WHEN M_発注基本.納品先使用ﾌﾗｸﾞ = 1 "
		xCommonSql = xCommonSql & "     THEN M_納品先.納品先住所 "
		xCommonSql = xCommonSql & "     ELSE '' "
		xCommonSql = xCommonSql & "     END 納品先住所 "

        
        'FROM
        xCommonSql = xCommonSql & "  FROM S_売上伝票HF WITH (NOLOCK)"
        'JOIN
        xCommonSql = xCommonSql & "  LEFT JOIN S_売上伝票MF WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=S_売上伝票MF.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.企業伝票番号=S_売上伝票MF.企業伝票番号)"
        xCommonSql = xCommonSql & " INNER JOIN M_企業 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=M_企業.企業CD)"
        xCommonSql = xCommonSql & " INNER JOIN M_店舗 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=M_店舗.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.店舗CD=M_店舗.店舗CD)"
        xCommonSql = xCommonSql & "  LEFT JOIN M_企業 M_FC企業 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (M_店舗.FCｵｰﾅｰ企業CD = M_FC企業.企業CD)"
        xCommonSql = xCommonSql & "  LEFT JOIN M_部門 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=M_部門.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.店舗CD=M_部門.店舗CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.部門CD=M_部門.部門CD)"
        xCommonSql = xCommonSql & " INNER JOIN M_企業仕入先 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=M_企業仕入先.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.仕入先CD=M_企業仕入先.仕入先CD)"
        xCommonSql = xCommonSql & " INNER JOIN M_仕入先 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.仕入先CD=M_仕入先.仕入先CD)"
        xCommonSql = xCommonSql & "  LEFT JOIN M_仕入先営業所 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.仕入先CD=M_仕入先営業所.仕入先CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.仕入先営業所CD=M_仕入先営業所.営業所CD)"
        xCommonSql = xCommonSql & " INNER JOIN M_企業食材 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票MF.企業CD=M_企業食材.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票MF.企業食材CD=M_企業食材.企業食材CD)"
        xCommonSql = xCommonSql & "  LEFT JOIN M_業者企業食材 WITH (NOLOCK)"
        xCommonSql = xCommonSql & "    ON (S_売上伝票HF.仕入先CD=M_業者企業食材.業者CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票MF.業者食材CD=M_業者企業食材.業者食材CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票MF.企業CD=M_業者企業食材.企業CD"
        xCommonSql = xCommonSql & "   AND S_売上伝票MF.企業食材CD=M_業者企業食材.企業食材CD)"
        If Cint(xKidouFlg) = 9 Then
			'企業ﾛｸﾞｲﾝ時
			xCommonSql = xCommonSql & " INNER JOIN (SELECT S_売上伝票MF.企業CD"
			xCommonSql = xCommonSql & "                   ,S_売上伝票MF.企業伝票番号"
			xCommonSql = xCommonSql & "               FROM S_売上伝票MF WITH (NOLOCK)"
			xCommonSql = xCommonSql & "              INNER HASH JOIN M_食材在庫情報_卸 WITH (NOLOCK)"
			xCommonSql = xCommonSql & "                 ON S_売上伝票MF.企業CD = M_食材在庫情報_卸.企業CD"
			xCommonSql = xCommonSql & "                AND S_売上伝票MF.業者食材CD = M_食材在庫情報_卸.業者食材CD"
			xCommonSql = xCommonSql & "                AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
			xCommonSql = xCommonSql & "              WHERE S_売上伝票MF.企業CD = " & apintKigyoCd
			xCommonSql = xCommonSql & "              GROUP BY S_売上伝票MF.企業CD"
			xCommonSql = xCommonSql & "                      ,S_売上伝票MF.企業伝票番号) TBL_食材在庫情報_卸"
			xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=TBL_食材在庫情報_卸.企業CD"
			xCommonSql = xCommonSql & "   AND S_売上伝票HF.企業伝票番号=TBL_食材在庫情報_卸.企業伝票番号)"
			xCommonSql = xCommonSql & "  LEFT JOIN S_倉庫伝票F WITH (NOLOCK)"
			xCommonSql = xCommonSql & "    ON (S_売上伝票HF.企業CD=S_倉庫伝票F.企業CD"
			xCommonSql = xCommonSql & "   AND S_売上伝票HF.企業伝票番号=S_倉庫伝票F.企業伝票番号)"
        End If
	'-- 納品先情報取得
		xCommonSql = xCommonSql & "   LEFT JOIN M_発注基本 WITH (NOLOCK) "
		xCommonSql = xCommonSql & "     ON S_売上伝票HF.企業CD = M_発注基本.企業CD  "
		xCommonSql = xCommonSql & "   LEFT JOIN M_納品先部門関連付け WITH (NOLOCK) "
		xCommonSql = xCommonSql & "     ON S_売上伝票HF.企業CD = M_納品先部門関連付け.企業CD  "
		xCommonSql = xCommonSql & "     AND S_売上伝票HF.店舗CD = M_納品先部門関連付け.店舗CD  "
		xCommonSql = xCommonSql & "     AND S_売上伝票HF.部門CD = M_納品先部門関連付け.部門CD  "
		xCommonSql = xCommonSql & "   LEFT JOIN M_納品先 WITH (NOLOCK) "
		xCommonSql = xCommonSql & "     ON M_納品先部門関連付け.企業CD = M_納品先.企業CD  "
		xCommonSql = xCommonSql & "     AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD  "
        
        'WHERE
		If Cint(xKidouFlg) = 0 Then
			'仕入先ﾛｸﾞｲﾝ時
			xCommonSql = xCommonSql & " WHERE S_売上伝票HF.仕入先CD=" & apintGyoshaCd
			xCommonSql = xCommonSql & "   AND S_売上伝票HF.仕入先営業所CD=" & apintGyoshaEigyoCd
			If apintSelKigyoCd <> "NOSELECT" Then  '企業選択有り
			    xCommonSql = xCommonSql & "   AND S_売上伝票HF.企業CD = " & apintSelKigyoCd
			End If
			If apintSelKamokuCd <> "NOSELECT" Then	'選択科目有り
				xCommonSql = xCommonSql & "   AND S_売上伝票HF.科目CD = " & apintSelKamokuCd
			End If
			If xPhase = 1 Then     'ｺﾏﾝﾄﾞﾎﾞﾀﾝより発行区分を変更
			    xCommonSql = xCommonSql & "   AND S_売上伝票HF.伝票発行区分=0"
			Else
			    xCommonSql = xCommonSql & "   AND S_売上伝票HF.伝票発行区分=1"
			End If
		Else
			'企業ﾛｸﾞｲﾝ時
			xCommonSql = xCommonSql & " WHERE S_売上伝票HF.企業CD=" & apintKigyoCd
		    xCommonSql = xCommonSql & "   AND S_売上伝票HF.仕入先CD = " & xShiireCd
			If xPhase = 1 Then     'ｺﾏﾝﾄﾞﾎﾞﾀﾝより発行区分を変更
			    xCommonSql = xCommonSql & "   AND ISNULL(S_倉庫伝票F.伝票発行区分,0)=0"
			Else
			    xCommonSql = xCommonSql & "   AND ISNULL(S_倉庫伝票F.伝票発行区分,0)=1"
			End If
		End If
        'WHERE共通
        If apintSelTenpoCd <> "NOSELECT" Then  '店舗選択有り
            xCommonSql = xCommonSql & "   AND S_売上伝票HF.店舗CD=" & apintSelTenpoCd
        End If
        xCommonSql = xCommonSql & "   AND S_売上伝票HF.売上日 BETWEEN '" & apstrShukkabiF & "' AND '" & apstrShukkabiT & "'"

    End If
    
    If CInt(xShutsuryokuKbn) = 1 Then
		xCommonSql = xCommonSql & " UNION "
		xCommonSql = xCommonSql & xCommonSql_sub
		xCommonSql = xCommonSql & " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ=0"
    End If
    
    afWorkInsertSql = True
	
End Function
%>
