<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/06 Ver 001 版数を001とする  by 林田
'*              : 2001/04/02 Ver 002 画面レイアウト変更、ソート順変更　by 山村
'*              : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向
	Dim aglngKigyo					'企業コード
	Dim agstrTiku					'地区コード
	Dim agstrHattyubi				'発注日
	Dim agstrYuzaID					'ユーザID
	Dim	agstrSakuseiYMD				'ワークテーブルデータ作成日時
	
'追加 Rev 1.1.1 2001/11/26 by yamamura ---s 
	Dim agintDateKbn				'指定日付区分(0:発注日,1:納品日)
'追加 Rev 1.1.1 2001/11/26 by yamamura ---e 
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'変数にセット
	call asDataSet

	'DB接続
	If Not(cfConnectDatabase) Then
		'エラーログ
        Call asOutputLogTxt("asMain","meisai.asp","","")
		Exit Sub
	End If

    '検索ボタン押下時のみワーク登録
    If afIsSearch Then
        'ワーク登録
        If Not afInsertWorkTable Then
            Exit Sub
        End If
    End If

	'明細表示
	call asMeisaiHTML

End Sub

Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 林田
'*  更新履歴　: Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************
	'変数にセット
	
	'表示件数
	if Request("selHyoujiKensuList") <> "" then
		agintHyoujiKensu = Request("selHyoujiKensuList")
	else
		agintHyoujiKensu = Request("hidHyoujiKensu")
	end if
		
	'トータルデータ
	aglngTotalData	 = Request("hidTotalData")	

	'ユーザID
	agstrYuzaID = Session("LogonID")

	'企業コード
	aglngKigyo = Session("wk_ComCD")
	
	'地区コード
	if Request("hidTiku") = ""  then
		if Request("selTikuList") = "NOSELECT" then
			agstrTiku = "NOSELECT"
		else
			agstrTiku = Clng(Request("selTikuList"))
		end if
	else
		agstrTiku = Request("hidTiku")
	end if

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'発注日
	if Request("hidHattyubi") = "" then
		agstrHattyubi   = Request("Hattyu_Year") _
						   & "/" & Right("00" & Request("Hattyu_Month"),2) _
						   & "/" & Right("00" & Request("Hattyu_Day"),2)
	else
		agstrHattyubi   = Request("hidHattyubi")
	end if

    '条件指定
	agintDateKbn = Request("hidShitei")

    '作成日時
    If Request("hidWorkTime") = "" Then
        agstrSakuseiYMD = cfSetDatetime()
	Else
		agstrSakuseiYMD = Request("hidWorkTime")
	End If
	
End Sub

'************************************************************************
'*	関数名	  : afIsSearch
'*	機能概要  : 検索時か画面遷移か判断
'*	引数	  : 無し
'*	戻り値    : True:検索ボタン押下、False:次のデータ、前のデータ、セレクト
'*	備考	  :
'*	更新履歴  : Rev.12.9.5 新規作成 by 田坂
'************************************************************************
Function afIsSearch
    If Request("hidWorkTime") = "" Then
        afIsSearch = True
    Else
        afIsSearch = False
    End If

End Function

'************************************************************************
'*	関数名	  : afInsertWorkTable
'*	機能概要  : ワークテーブル登録
'*	引数	  : 無し
'*	戻り値    : True:成功、False:失敗
'*	備考	  :
'*	更新履歴  : Rev.12.8.31 新規作成 by 田坂
'************************************************************************
Function afInsertWorkTable()
	Dim xSql

    xSql = ""
    xSql = xSql & "INSERT INTO WH_発注状況照会  "
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗.店舗CD "
    xSql = xSql & "    , '" & SESSION.SessionID & "' AS SESSIONID "
    xSql = xSql & "    , '" & agstrSakuseiYMD & "' AS 作成日時 "
    xSql = xSql & "    , M_地区.地区CD "
    xSql = xSql & "    , M_地区.地区名称 "
    xSql = xSql & "    , M_店舗.店舗名称 "
    xSql = xSql & "    , ISNULL(H_発注F.発注状況, '×') AS 発注状況 "
    xSql = xSql & "    , ISNULL(H_発注F.最終発注時間, '') AS 最終発注時間 "
    xSql = xSql & "    , H_発注F.発注件数 "
    xSql = xSql & "    , H_発注F.発注金額  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
    xSql = xSql & "    LEFT JOIN M_地区  "
    xSql = xSql & "        ON M_地区.企業CD = M_店舗.企業CD  "
    xSql = xSql & "        AND M_地区.地区CD = M_店舗.地区CD  "
    '条件指定毎にSQLを生成
    Select Case agintDateKbn
        Case 0  '発注日指定(確定分のみ)
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "            , '○'                  AS 発注状況 "
            xSql = xSql & "            , MAX(H_発注F.更新日付) AS 最終発注時間 "
            xSql = xSql & "            , COUNT(H_発注F.ID)     AS 発注件数 "
            xSql = xSql & "            , SUM(H_発注F.発注金額) AS 発注金額  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            H_発注F  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            H_発注F.企業CD = " & Session("wk_ComCD")
            xSql = xSql & "            AND H_発注F.発注日 = '" & agstrHattyubi & "'  "
            xSql = xSql & "            AND H_発注F.発注数量 <> 0  "
            xSql = xSql & "            AND H_発注F.発注締ﾌﾗｸﾞ = 1  "
            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "    ) AS H_発注F  "
            xSql = xSql & "        ON H_発注F.企業CD = M_店舗.企業CD  "
            xSql = xSql & "        AND H_発注F.店舗CD = M_店舗.店舗CD  "
        Case 1  '納品日指定(未確定分含む)
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "            , '○'                      AS 発注状況 "
            xSql = xSql & "            , MAX(H_発注F.最終発注時間) AS 最終発注時間 "
            xSql = xSql & "            , SUM(H_発注F.発注件数)     AS 発注件数 "
            xSql = xSql & "            , SUM(H_発注F.発注金額)     AS 発注金額  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      H_発注F.企業CD "
            xSql = xSql & "                    , H_発注F.店舗CD "
            xSql = xSql & "                    , MAX(H_発注F.更新日付)         AS 最終発注時間 "
            xSql = xSql & "                    , COUNT(H_発注F.ID)             AS 発注件数 "
            xSql = xSql & "                    , SUM(H_発注F.発注金額)         AS 発注金額  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    H_発注F  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    H_発注F.企業CD = " & Session("wk_ComCD")
            xSql = xSql & "                    AND H_発注F.発注数量 <> 0  "
            xSql = xSql & "                    AND H_発注F.納品日 = '" & agstrHattyubi & "'  "
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    H_発注F.企業CD "
            xSql = xSql & "                    , H_発注F.店舗CD  "
            xSql = xSql & "                UNION ALL  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      H_発注予定F.企業CD "
            xSql = xSql & "                    , H_発注予定F.店舗CD "
            xSql = xSql & "                    , MAX(H_発注予定F.更新日付)     AS 最終発注時間 "
            xSql = xSql & "                    , COUNT(H_発注予定F.ID)         AS 発注件数 "
            xSql = xSql & "                    , SUM(H_発注予定F.発注予定金額) AS 発注金額  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    H_発注予定F  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    H_発注予定F.企業CD = " & Session("wk_ComCD")
            xSql = xSql & "                    AND H_発注予定F.発注予定数量 <> 0  "
            xSql = xSql & "                    AND H_発注予定F.納品日 = '" & agstrHattyubi & "' "
            xSql = xSql & "                    AND H_発注予定F.発注日 = ''  "
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    H_発注予定F.企業CD "
            xSql = xSql & "                    , H_発注予定F.店舗CD "
            xSql = xSql & "            ) AS H_発注F  "
            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "    ) AS H_発注F  "
            xSql = xSql & "        ON H_発注F.企業CD = M_店舗.企業CD  "
            xSql = xSql & "        AND H_発注F.店舗CD = M_店舗.店舗CD  "
        Case 2  '指定無し(発注締前のみ)
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "            , '○'                      AS 発注状況 "
            xSql = xSql & "            , MAX(H_発注F.最終発注時間) AS 最終発注時間 "
            xSql = xSql & "            , SUM(H_発注F.発注件数)     AS 発注件数 "
            xSql = xSql & "            , SUM(H_発注F.発注金額)     AS 発注金額  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      H_発注F.企業CD "
            xSql = xSql & "                    , H_発注F.店舗CD "
            xSql = xSql & "                    , MAX(H_発注F.更新日付)         AS 最終発注時間 "
            xSql = xSql & "                    , COUNT(H_発注F.ID)             AS 発注件数 "
            xSql = xSql & "                    , SUM(H_発注F.発注金額)         AS 発注金額  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    H_発注F  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    H_発注F.企業CD = " & Session("wk_ComCD")
            xSql = xSql & "                    AND H_発注F.発注数量 <> 0  "
            xSql = xSql & "                    AND H_発注F.発注締ﾌﾗｸﾞ = 0  "
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    H_発注F.企業CD "
            xSql = xSql & "                    , H_発注F.店舗CD  "
            xSql = xSql & "                UNION ALL  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      H_発注予定F.企業CD "
            xSql = xSql & "                    , H_発注予定F.店舗CD "
            xSql = xSql & "                    , MAX(H_発注予定F.更新日付)     AS 最終発注時間 "
            xSql = xSql & "                    , COUNT(H_発注予定F.ID)         AS 発注件数 "
            xSql = xSql & "                    , SUM(H_発注予定F.発注予定金額) AS 発注金額  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    H_発注予定F  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    H_発注予定F.企業CD = " & Session("wk_ComCD")
            xSql = xSql & "                    AND H_発注予定F.発注予定数量 <> 0  "
            xSql = xSql & "                    AND H_発注予定F.発注日 = ''  "
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    H_発注予定F.企業CD "
            xSql = xSql & "                    , H_発注予定F.店舗CD "
            xSql = xSql & "            ) AS H_発注F  "
            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            H_発注F.企業CD "
            xSql = xSql & "            , H_発注F.店舗CD "
            xSql = xSql & "    ) AS H_発注F  "
            xSql = xSql & "        ON H_発注F.企業CD = M_店舗.企業CD  "
            xSql = xSql & "        AND H_発注F.店舗CD = M_店舗.店舗CD  "
    End Select
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = " & Session("wk_ComCD")
    xSql = xSql & "    AND EXISTS(  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_店舗詳細  "
    xSql = xSql & "            LEFT JOIN M_企業修正  "
    xSql = xSql & "                ON M_企業修正.企業CD = M_店舗詳細.企業CD  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_店舗詳細.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_店舗詳細.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 >= CONVERT(VARCHAR,DATEADD(MONTH, M_企業修正.終了店舗表示期間 * - 1, "
    Select Case agintDateKbn
    Case 0,1 '日付指定有り
        xSql = xSql & "            '" & agstrHattyubi & "' "
    Case 2   '日付指定無し
        xSql = xSql & "            GETDATE() "
    End Select
    xSql = xSql & "            ),111) "
    xSql = xSql & "    ) "

    If afIsHonbu() Then
        '本部ログインの場合
        If agstrTiku <> "NOSELECT" Then
            '地区指定有りの場合
            xSql = xSql & "    AND M_店舗.地区CD = " & agstrTiku
        End If
    Else
        '店舗ログインの場合
        xSql = xSql & "    AND M_店舗.店舗CD = " & Session("WK_BrcCD")
    End If

	'SQL実行
	If Not cfExecSql(xSql) Then
	    Call asOutputLogTxt("afInsertWorkTable","meisai.asp",xSql,"")
        Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If

	afInsertWorkTable = True

End Function

Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/22 Ver 002 by 林田 SESSIONID,作成日時追加
'*  更新履歴　: 2001/03/23 Ver 003 by 林田 ストアドの使い方変更
'*  更新履歴  : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************
Dim apstrSql			'SQL文字列
	
	apstrSql = " SELECT" & _
				" 地区CD" & _
				",地区名" & _
				",店舗CD" & _
				",店舗名" & _
				",発注状況" & _
				",最終発注時間" & _
				",発注件数" & _
				",発注金額" & _
				" FROM WH_発注状況照会" & _
				" WHERE" & _
				" ((SESSIONID ='" &  SESSION.SessionID & "') AND" & _
				" (作成日時    ='" &  agstrSakuseiYMD & "'))" 
	apstrSql = apstrSql & " ORDER BY 地区CD,店舗CD"

	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)

	'戻り値
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		Call asOutputLogTxt("asMeisaiHTML", "meisai.asp", apstrSql, "")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	

End Sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'*            : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************
Dim xIdx
Dim xCurrentPage

    xCurrentPage = CLng(agintRcdNum)/CLng(agintHyoujiKensu)+1
	%>
	
	<BODY onload="parent.fraCommand.asjEnableCommand();">

	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=740>
		<TR>

			<TD width=20% >　</TD>
			<TD width=60% align=center>

	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE
	%>
	
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>			
				</TD>

	<%
	'最後のページのときの処理
	case BUTTON_BACK
	%>

		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="MoveBeforePage();">

				</TD>

	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>

		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="MoveBeforePage();">

				</TD>

	<%	
	'最初のページのときの処理
	case BUTTON_NEXT
	%>
	
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25% align=right>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>
				</TD>
			
	<%
	end select
	%>

	<TD width=50% align=center>
		<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
			   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
			   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
				<TR>		
				<TD NOWRAP ALIGN="center" bgcolor=<% = ORDER_TABLE_TITLE %> height=21px>
					<FONT color=white>件数：</FONT>
					<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
					<FONT color=white>件（</FONT>
                    <select id="idSelPage" name="selPage" style="WIDTH: 45px" onchange="MoveSelectPage(this.value);">
                    <%For xIdx=1 To (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu
                        If xIdx = xCurrentPage Then
                            %><option value="<%=xIdx%>" selected><%=xIdx%></option><%
                        Else
                            %><option value="<%=xIdx%>"><%=xIdx%></option><%
                        End if
                    next%>
                    </select>
					<FONT color=white>/ <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）</FONT>
				</TD>
				</TR>	
		</TABLE>	
	</TD>
						
	<TD width=25% align=left>

	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
				<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
				onclick="MoveNextPage();">
				</TD>
			</TR>
		</TABLE>			
	<%
	else
	%>

				</TD>
			</TR>
		</TABLE>			
	
	<%	
	end if	

	call asKekkaTbl	
	
	%>

	</TD>
	</TR>
	</table>		

		<!--ページ遷移用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmTransition" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou">
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<INPUT type="hidden" name="hidTiku" value="<% = agstrTiku %>">
			<INPUT type="hidden" name="hidHattyubi" value="<% = agstrHattyubi %>">
			<INPUT type="hidden" name="hidWorkTime" value="<% = agstrSakuseiYMD %>">
		</FORM>

	</BODY>
	</HTML>

<script type="text/javascript">
//次ページへ移動
function MoveNextPage()
{
	frmTransition.hidKensakuHoukou.value=1;
    MovePage();
}
//前ページへ移動
function MoveBeforePage()
{
	frmTransition.hidKensakuHoukou.value=2;
    MovePage();
}
//指定ページへ移動
function MoveSelectPage(xNum)
{
	frmTransition.hidKensakuHoukou.value=1;
	frmTransition.hidRcdNumber.value=<%=agintHyoujiKensu%> * (xNum - 2);
    MovePage();
}
//ページ移動
function MovePage()
{
	frmTransition.submit();
}
</script>
<%
End sub

Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim apstrJyokyo		'発注状況ワーク
	Dim apstrKensu		'件数
	Dim apstrKingaku	'金額
	
	%>

<center>
	<TABLE WIDTH="760px" height="24px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>

		<tr>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">地区<br>コード</font>
			</td>
			<td noWrap width="180px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">地区名</font>
			</td>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗<br>コード</font>
			</td>
			<td noWrap width="180px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗名</font>
			</td>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注<br>状況</font>
			</td>
			<td noWrap width="130px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">最終発注時間</font>
			</td>
			<td noWrap width="60px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注件数</font>
			</td>
			<td noWrap width="70px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注金額</font>
			</td>
		</tr>
<%

		For apintCounter = 0 To Ubound(agstrTblData,2)
			
			'発注件数(H_発注F・H_発注確定管理FにデータがないときはNullで表示する)
			if not(isnull(agstrTblData(6,apintCounter))) then
				apstrKensu = FormatNumber(cfSetZero(agstrTblData(6,apintCounter)),0)
			else
				apstrKensu = cfSetSpace(agstrTblData(6,apintCounter))
			end if

			'発注金額(H_発注F・H_発注確定管理FにデータがないときはNullで表示する)
			if not(isnull(agstrTblData(7,apintCounter))) then
				apstrKingaku = FormatNumber(cfSetZero(agstrTblData(7,apintCounter)),0)
			else
				apstrKingaku = cfSetSpace(agstrTblData(7,apintCounter))
			end if

%>
		<tr>
			<!--地区コード-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= cfSetSpace(agstrTblData(0,apintCounter)) %></td>
			<!--地区名-->
			<td noWrap width="180px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(1,apintCounter)) %></td>
			<!--店舗コード-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= cfSetSpace(agstrTblData(2,apintCounter)) %></td>
			<!--店舗名-->
			<td noWrap width="180px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(3,apintCounter)) %>
			<!--発注状況-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="center">
				<%= cfSetSpace(agstrTblData(4,apintCounter))  %></td>
			<!--最終発注時間-->
			<td noWrap width="130px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(5,apintCounter)) %></td>
			<!--発注件数-->
			<td noWrap width="60px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= apstrKensu %></td>
			<!--発注金額-->
			<td noWrap width="70px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= apstrKingaku %></td>
		</tr>
<%
		Next
%>
	</TABLE></center>
<%
End Sub

Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*            : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************
	'HTML作成
%>
    <body  onload="parent.fraCommand.asjEnableCommand();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
End Sub
%>
