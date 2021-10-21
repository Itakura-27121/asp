<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/12 Rev 9.6.12 版数を001とする          by 北原
'*				  : 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*                : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>

<%	
	'変数宣言
	Dim agintError			    'ｴﾗｰｺｰﾄﾞ
	Dim	aglngShiireCd		    '仕入先ｺｰﾄﾞ
	Dim aglngEigyouCd		    '営業所ｺｰﾄﾞ
	Dim aglngKigyouCd		    '企業ｺｰﾄﾞ
	Dim agstrKigyouNm           '企業名称
	Dim agstrNouhinbi           '納品日From
	Dim agstrNouhinbiTo         '納品日To 
	Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位) 
	Dim asstrRadData			'出力方法(1;食材別2;店舗別3;食材単位)
	Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
	
	Dim aglngPhase              '処理ﾌｪｰｽﾞ(0;初期値1;店舗情報表示10;明細画面表示11;ﾌﾟﾚﾋﾞｭｰ画面表示12;ﾀﾞｳﾝﾛｰﾄﾞ画面表示)
	Dim apintTenpoFlg           '店舗ﾌﾗｸﾞ(1のとき店舗用明細画面の表示)
	'ﾍﾟｰｼﾞ遷移
	Dim apintRcdNum				'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	Dim agstrTblData()			'検索結果ﾃﾞｰﾀ
	Dim aglngTotalData			'検索ﾃﾞｰﾀ総数
	Dim agblnResultFlg			'検索結果ﾌﾗｸﾞ
	Dim apintKensakuHoukou      '検索方向
	Dim apintHyojiKensu         '表示件数(企業一覧)
	Dim apintHyojiKensu2        '表示件数(食材一覧)
	'定数
	Const COL_KIGYOUCD     = 0  '企業ｺｰﾄﾞ
	Const COL_KIGYOUNM     = 1  '企業名称
	Const COL_TENPOCD      = 0  '店舗ｺｰﾄﾞ
	Const COL_TENPONM      = 1  '店舗名称
	Const COL_MIKENSU      = 2  '未確定件数
	Const COL_YOTEIKINGAKU = 3  '受注予定金金額
	
	'ﾒｲﾝ
	Call asMain

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
			
	'ﾌｨｰﾙﾄﾞ設定
	agintError      = Request("hidWorkError")       'ｴﾗｰｺｰﾄﾞ
	aglngShiireCd   = Request("hidSiiresakiCd")     '仕入先ｺｰﾄﾞ
	aglngEigyouCd   = Request("hidEigyosyoCd")      '営業所ｺｰﾄﾞ
	aglngKigyouCd   = Request("hidKigyouCd")        '企業ｺｰﾄﾞ 
	agstrKigyouNm   = Request("hidKigyouNm")        '企業名称
	agstrNouhinbi   = Request("hidNouhinbi")        '納品日From
	agstrNouhinbiTo  = Request("hidNouhinbiTo")     '納品日To 
	asstrJoken      = Request("rdbJoken")           '出力条件 
	asstrRadData    = Request("rdbDisp")            '出力方法
	asstrSort       = Request("rdbSort")            '出力順 
	aglngPhase      = Request("hidPhase")           '処理ﾌｪｰｽﾞ
	apintTenpoFlg   = Request("hidTenpoFlg")        '店舗ﾌﾗｸﾞ
	apintHyojiKensu = Request("selKensuList")       '表示件数(企業一覧)
	apintHyojiKensu2 = Request("selKensuList2")     '表示件数(食材一覧)
	apintRcdNum     = clng(Request("hidRcdNumber")) '検索開始レコード位置設定
	If Request("hidKensakuHoukou") = "" Then        '検索方向
		apintKensakuHoukou = 0
	Else
		apintKensakuHoukou = Request("hidKensakuHoukou")
	End If
	
	'ｴﾗｰ画面の表示
	If agintError <> "1" And agintError <> "" Then
		Call asDisplayMsg(Cint(agintError))
		Exit Sub
	End if
	
	If apintTenpoFlg = "1" Then
		'店舗ﾃﾞｰﾀ取得
		If afGetTenpoData() = False Then
			Exit Sub
		End If
	Else
		'企業ﾃﾞｰﾀ取得
		If afGetKigyouData() = False Then
			Exit Sub
		End If
	End If
		
	'画面表示
	Call asEditHTML
	
	'javascript書出
	Call asJavascript()
	
	'データベース接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afGetKigyouData()
'************************************************************************
'*  関数名　　: Function afGetKigyouData()
'*  版数　　　: 001
'*  機能概要　: H_発注・H_発注予定Fに存在する企業ﾃﾞｰﾀを表示する
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする        by 北原
'*  更新履歴　: 2010/06/07 Rev 10.6.7 納品日条件を期間に変更 by 西野
'************************************************************************
On Error Resume Next

	afGetKigyouData = False
	
	'SQL文作成

	xStr = " "
	xStr = xStr & "SELECT DISTINCT "
	xStr = xStr & "		M_企業.企業CD, "
	xStr = xStr & "		M_企業.企業略称, "
	xStr = xStr & "		SUM(ISNULL(未確定件数,0)) AS 未確定件数, "
	xStr = xStr & "		SUM(ISNULL(受注予定金額,0)) AS 受注予定金額 "
	xStr = xStr & "FROM "
	
	'**企業情報**
	xStr = xStr & "		(SELECT DISTINCT "
	xStr = xStr & "			M_企業.企業CD, "
	xStr = xStr & "			M_企業.企業略称 "
	xStr = xStr & "		FROM "	
	xStr = xStr & "			M_店舗仕入先選択 "
	xStr = xStr & "		LEFT JOIN M_仕入先営業所設定 ON "
	xStr = xStr & "				M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD AND "
	xStr = xStr & "				M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD AND "
	xStr = xStr & "				M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD "
	xStr = xStr & "		INNER JOIN M_企業仕入先 ON "
	xStr = xStr & "				M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD AND "
	xStr = xStr & "				M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
	xStr = xStr & "		INNER JOIN M_企業 ON "
	xStr = xStr & "				M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xStr = xStr & "		WHERE M_店舗仕入先選択.仕入先CD = " & aglngShiireCd
	If aglngEigyouCd <> "0" Then
		xStr = xStr & "		AND	M_仕入先営業所設定.営業所CD = " & aglngEigyouCd
	End If
	If aglngKigyouCd <> "0" Then
		xStr = xStr & "		AND M_企業.企業CD =" & aglngKigyouCd
	End If
	xStr = xStr & "		)M_企業 "		
	xStr = xStr & "LEFT JOIN "
    xStr = xStr & "		( "	
    '**H_発注F**
	xStr = xStr & "				SELECT "
	xStr = xStr & "						H_発注F.企業CD AS 発注企業CD, "
	xStr = xStr & "						COUNT(H_発注F.企業CD) AS 未確定件数, "
	xStr = xStr & "						SUM(H_発注F.発注金額) AS 受注予定金額 "
	xStr = xStr & "				FROM  H_発注F "
	xStr = xStr & "				LEFT JOIN M_企業 ON "
	xStr = xStr & "						H_発注F.企業CD=M_企業.企業CD "
	xStr = xStr & "				WHERE "
	xStr = xStr & "						納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "						納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "						仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "						営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "						発注締フラグ=0 AND"
	xStr = xStr & "						発注数量<>0 "
	If aglngKigyouCd <> "0" Then
		xStr = xStr & "					AND H_発注F.企業CD =" & aglngKigyouCd
	End If
	xStr = xStr & "				GROUP BY H_発注F.企業CD "
	
	xStr = xStr & "				UNION ALL "
	
	'**H_発注予定F**
	xStr = xStr & "				SELECT "
	xStr = xStr & "						H_発注予定F.企業CD AS 発注企業CD, "
	xStr = xStr & "						COUNT(H_発注予定F.企業CD) AS 未確定件数, "
	xStr = xStr & "						SUM(H_発注予定F.発注予定金額) AS 受注予定金額 "
	xStr = xStr & "				FROM  H_発注予定F "
	xStr = xStr & "				LEFT JOIN M_企業 ON "
	xStr = xStr & "						H_発注予定F.企業CD=M_企業.企業CD "
	xStr = xStr & "				WHERE "
	xStr = xStr & "						納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "						納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "						仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "						営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "						発注日='' AND"
	xStr = xStr & "						発注予定数量<>0 "
	If aglngKigyouCd <> "0" Then
		xStr = xStr & "					AND H_発注予定F.企業CD =" & aglngKigyouCd
	End If
	xStr = xStr & "				GROUP BY H_発注予定F.企業CD "
	xStr = xStr & "		)発注F ON "
	xStr = xStr & "M_企業.企業CD = 発注F.発注企業CD "
	'[ｸﾞﾙｰﾌﾟ化]
	xStr = xStr & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	'[表示順]
	xStr = xStr & " ORDER BY M_企業.企業CD "
		
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	Select Case agblnResultFlg
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		Call asDisplayMsg(0)
		Exit Function
	Case SQL_NG
	'エラー
		Call asDisplayMsg(999)
		Call csOutputLogTxt(err.number, "afGetKigyouData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
		Exit Function
	Case Else
	End Select
	
	afGetKigyouData = True

end Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData()
'*  版数　　　: 001
'*  機能概要　: H_発注・H_発注予定Fに存在する店舗ﾃﾞｰﾀを表示する
'*  引数　　　: 無し
'*  戻り値　　:True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする        by 北原
'*  更新履歴　: 2010/06/07 Rev 10.6.7 納品日条件を期間に変更 by 西野
'************************************************************************
On Error Resume Next

	afGetTenpoData = False
	
	'SQL文作成
	
	'**H_発注F**
	xStr = " "
	xStr = xStr & "SELECT "
	xStr = xStr & "		発注店舗CD, "
	xStr = xStr & "		店舗名称, "
	xStr = xStr & "		SUM(未確定件数) AS 未確定件数, "
	xStr = xStr & "		SUM(受注予定金額) AS 受注予定金額 "
	xStr = xStr & "FROM "
    xStr = xStr & "( "
	xStr = xStr & "		SELECT "
	xStr = xStr & "				H_発注F.店舗CD AS 発注店舗CD, "
	xStr = xStr & "				M_店舗.店舗名称 AS 店舗名称, "
	xStr = xStr & "				COUNT(H_発注F.店舗CD) AS 未確定件数, "
	xStr = xStr & "				SUM(H_発注F.発注金額) AS 受注予定金額 "
	xStr = xStr & "		FROM  H_発注F "
	xStr = xStr & "		LEFT JOIN M_店舗 ON "
	xStr = xStr & "				H_発注F.企業CD=M_店舗.企業CD AND "
	xStr = xStr & "				H_発注F.店舗CD=M_店舗.店舗CD "
	xStr = xStr & "		WHERE "
	xStr = xStr & "				納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "				納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "				H_発注F.企業CD=" & aglngKigyouCd & " AND "
	xStr = xStr & "				仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "				営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "				発注締フラグ=0 AND"
	xStr = xStr & "				発注数量<>0 "
	xStr = xStr & "		GROUP BY H_発注F.店舗CD,M_店舗.店舗名称 "
	
	xStr = xStr & "		UNION ALL "
	
	'**H_発注予定F**
	xStr = xStr & "		SELECT "
	xStr = xStr & "				H_発注予定F.店舗CD AS 発注店舗CD, "
	xStr = xStr & "				M_店舗.店舗名称 AS 店舗名称, "
	xStr = xStr & "				COUNT(H_発注予定F.店舗CD) AS 未確定件数, "
	xStr = xStr & "				SUM(H_発注予定F.発注予定金額) AS 受注予定金額 "
	xStr = xStr & "		FROM  H_発注予定F " 
	xStr = xStr & "		LEFT JOIN M_店舗 ON "
	xStr = xStr & "				H_発注予定F.企業CD=M_店舗.企業CD AND "
	xStr = xStr & "				H_発注予定F.店舗CD=M_店舗.店舗CD "
	xStr = xStr & "		WHERE "
	xStr = xStr & "				納品日 >= '" & agstrNouhinbi & "' AND "
	xStr = xStr & "				納品日 <= '" & agstrNouhinbiTo & "' AND "
	xStr = xStr & "				H_発注予定F.企業CD=" & aglngKigyouCd & " AND "
	xStr = xStr & "				仕入先CD=" & aglngShiireCd & " AND "
	xStr = xStr & "				営業所CD=" & aglngEigyouCd & " AND "
	xStr = xStr & "				発注日='' AND"
	xStr = xStr & "				発注予定数量<>0 "
	xStr = xStr & "		GROUP BY H_発注予定F.店舗CD,M_店舗.店舗名称 "
	xStr = xStr & ")発注F "
		
	xStr = xStr & "GROUP BY 発注店舗CD,店舗名称 "
	
	'[表示順]
	xStr = xStr & " ORDER BY 発注店舗CD"
		
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	Select Case agblnResultFlg
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		Call asDisplayMsg(0)
		Exit Function
	Case SQL_NG
	'エラー
		Call asDisplayMsg(999)
		Call csOutputLogTxt(err.number, "afGetTenpoData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjr240")
		Exit Function
	Case Else
	End Select
	
	afGetTenpoData = True

End Function
%>

<%
Function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
Dim acintNumIn
Dim apintNum
Dim apintKekka
Dim apintLen
   
    if xNum <> "" then
		acintNumIn = Split(xNum,".")
		apintNum = acintNumIn(0)
		select case len(apintNum)
		case 1,2,3
			apintKekka = apintNum
		case 6,5,4
			apintLen = len(apintNum) - 3
			apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)				
		case 7,8,9
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	
		end select
	
		if ubound(acintNumIn,1)>0 then
		apintKekka = apintKekka & "." & acintNumIn(1)
		end if
	end if
	cfKanmaformat = apintKekka

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim titleKey

	'改ページボタン表示判別
	select case agblnResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
	xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	end select

'HTML作成
%>

<BODY onload="frmMeisai.hidOldKensu.value=frmMeisai.selPage.value;fncSetChk();">
    <CENTER>
	<FORM action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false"> 
	
	<TABLE align="center" width="700px">
	<TR height="42px">
		<TD nowrap align ="left" valign ="bottom" width="130px" >
		<INPUT type="button" value="全選択" name="btnZenSentaku" style="WIDTH:60px;HEIGHT:23px;" onclick="Sentaku();">
		<INPUT type="button" value="全解除" name="btnZenKaiijyo" style="WIDTH:60px;HEIGHT:23px;" onclick="Sentakukaisyo();"></TD>
		<TD nowrap><FONT color="red">注）締時間前の未確定データが表示されます。締時間後の確定データは受注確定照会等でご確認ください。</BR>
			締時間付近での検索時は、画面を切り替えると件数や金額が変わる場合がございますのでご注意ください。</FONT></TD>
	</TR>
	</TABLE>
	<TABLE align="center">
	<TR height="21px">
		<TD nowrap align="right" width="80px"><%=xButtonBack%></TD>
		<TD nowrap width="260px">
		<TABLE width="100%" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<TR height="21px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap align="center" width="100%" border="1">
			<FONT color="white">件数：
			<STRONG><% = aglngTotalData %></STRONG>
			件（</FONT>
			<select name="selPage" style="width: 45px" onchange="MovePage(this.value,<%=ubound(agstrTblData,2)+1%>);">
			<%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
				if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
					%><OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION><%
				else
					%><OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
				end if
			next%></select>
			<FONT color="white">/ <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）</FONT>
			</TD></TR></TABLE></TD>
			<INPUT type="hidden" name="hidOldKensu">
		<TD nowrap align="left" width="80px"><%=xButtonNext%></TD>
	</TR>
	</TABLE>
	
	<TABLE width="700px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	
<%If apintTenpoFlg = "1" Then '店舗情報%>	
	
	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR height="25px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap width="50px" align="center"><FONT color="white">選択</FONT></TD>
		<TD nowrap width="100px" align="center"><FONT color="white">店舗コード</FONT></TD>
		<TD nowrap width="390px" align="center"><FONT color="white">店舗名称</FONT></TD>
		<TD nowrap width="60px" align="center"><FONT color="white">受注予定件数</FONT></TD>
		<TD nowrap width="100px" align="center"><FONT color="white">受注予定金額</FONT></TD>
	</TR>
	
	<!--【ﾗﾍﾞﾙ】企業情報-->
	<TR height="25px" bgcolor="peachpuff">
		<TD nowrap align="left" colspan="5">(<%=aglngKigyouCd%>)<%=agstrKigyouNm%></TD>
	</TR>
	
	<!--【ﾁｪｯｸﾎﾞｯｸｽ・ﾘﾝｸ・ﾗﾍﾞﾙ】ﾃﾞｰﾀ項目-->
	<%For xIdx = 0 To Ubound(agstrTblData,2)%>
	<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<TD nowrap align="center"><INPUT type="checkbox" value="<%=agstrTblData(COL_TENPOCD,xIdx)%>" name="chkSelect" onclick="fncUpdateHidChkFlg(this.value,this.checked);"></TD>
		<TD nowrap align="right"><%=agstrTblData(COL_TENPOCD,xIdx)%></TD>
		<TD nowrap align="left"><%=agstrTblData(COL_TENPONM,xIdx)%></TD>
		<TD nowrap align="right"><%=cfKanmaformat(agstrTblData(COL_MIKENSU,xIdx))%></TD>
		<TD nowrap align="right"><%=cfKanmaformat(agstrTblData(COL_YOTEIKINGAKU,xIdx))%></TD>
	</TR>	
	<%Next%>

<%Else%>

	<!--【ﾗﾍﾞﾙ】ﾀｲﾄﾙ-->
	<TR height="25px" bgcolor="<% = REFER_TABLE_TITLE %>">
		<TD nowrap width="50px" align="center"><FONT color="white">選択</FONT></TD>
		<TD nowrap width="100px" align="center"><FONT color="white">企業コード</FONT></TD>
		<TD nowrap width="390px" align="center"><FONT color="white">企業名称</FONT></TD>
		<TD nowrap width="60px" align="center"><FONT color="white">受注予定件数</FONT></TD>
		<TD nowrap width="100px" align="center"><FONT color="white">受注予定金額</FONT></TD>
	</TR>
	
	<!--【ﾁｪｯｸﾎﾞｯｸｽ・ﾘﾝｸ・ﾗﾍﾞﾙ】ﾃﾞｰﾀ項目-->
	<%For xIdx = 0 To Ubound(agstrTblData,2)%>
	<TR height="25px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<!--発注F/発注予定fが存在しない場合-->
		<%If agstrTblData(COL_MIKENSU,xIdx) = "0" Then%>
		<TD nowrap align="center"><INPUT type="checkbox" value="<%=agstrTblData(COL_KIGYOUCD,xIdx)%>" name="chkSelect" disabled></TD>
		<TD nowrap align="right"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></TD>
		<TD nowrap align="left"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></TD>
		<%Else%>
		<!--発注F/発注予定fが存在する場合-->
		<TD nowrap align="center"><INPUT type="checkbox" value="<%=agstrTblData(COL_KIGYOUCD,xIdx)%>" name="chkSelect" onclick="fncUpdateHidChkFlg(this.value,this.checked);"></TD>
		<TD nowrap align="right"><a href="javascript:afTrans(<%=agstrTblData(COL_KIGYOUCD,xIdx)%>,'<%=agstrTblData(COL_KIGYOUNM,xIdx)%>')"><%=agstrTblData(COL_KIGYOUCD,xIdx)%></a></TD>
		<TD nowrap align="left"><a href="javascript:afTrans(<%=agstrTblData(COL_KIGYOUCD,xIdx)%>,'<%=agstrTblData(COL_KIGYOUNM,xIdx)%>')"><%=agstrTblData(COL_KIGYOUNM,xIdx)%></a></TD>
		<%End If%>
		<TD nowrap align="right"><%=cfKanmaformat(agstrTblData(COL_MIKENSU,xIdx))%></TD>
		<TD nowrap align="right"><%=cfKanmaformat(agstrTblData(COL_YOTEIKINGAKU,xIdx))%></TD>
	</TR>	
	<%Next%>
	
<%End If%>
	
	<!--【引継項目】ﾍﾟｰｼﾞ遷移-->
		<INPUT type="hidden" name="selKensuList" value="<%=apintHyojiKensu%>">			
		<INPUT type="hidden" name="hidKensakuHoukou">				
		<INPUT type="hidden" name="hidRcdNumber" value="<%=apintRcdNum%>">
		<INPUT type="hidden" name="hidDispKensu" value="<%=ubound(agstrTblData,2)+1%>">
		<INPUT type="hidden" name="hidTotalData" value="<%=clng(aglngTotalData)%>">
	<!--【引継項目】その他項目-->			
		<INPUT type="hidden" name="hidSiiresakiCd" value="<%=aglngShiireCd%>">
		<INPUT type="hidden" name="hidEigyosyoCd" value="<%=aglngEigyouCd%>">
		<INPUT type="hidden" name="hidKigyouCd" value="<%=aglngKigyouCd%>">
		<INPUT type="hidden" name="hidKigyouNm" value="<%=agstrKigyouNm%>">
		<INPUT type="hidden" name="hidNouhinbi" value="<%=agstrNouhinbi%>">
		<INPUT type="hidden" name="hidNouhinbiTo" value="<%=agstrNouhinbiTo%>">	
		<INPUT type="hidden" name="rdbJoken" value="<%=asstrJoken%>">
		<INPUT type="hidden" name="rdbDisp" value="<%=asstrRadData%>">
		<INPUT type="hidden" name="rdbSort" value="<%=asstrSort%>">
		<INPUT type="hidden" name="hidPhase" value="<%=aglngPhase%>">
		<INPUT type="hidden" name="hidTenpoFlg" value=<%=apintTenpoFlg%>>
    </TR>
    </TABLE>
	
	</FORM>
	</CENTER>
	</BODY>
	<script language="JavaScript">
	<!--

		parent.fraCommand.afDisOff();
		
        
	//-->
	</script>
	</HTML>

<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
	Dim apstrMsg
	
	Select Case apintMsgCd
		Case 0
			apstrMsg = "検索データはありませんでした"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<SCRIPT language="javascript">
<!--
	
	parent.fraCommand.afDisOff();
	
-->
</SCRIPT>
	
<BODY>
	<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD nowrap align="center">
			<CENTER>
			<FONT color="red"><STRONG><% = apstrMsg%></STRONG></FONT>
			</CENTER>
		</TD>
	</TR>
	</TABLE>
</BODY>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</HTML>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'*            : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時
function MovePage(xNum)
{
var xNumber;
    frmMeisai.action='meisai.asp';
    frmMeisai.target='fraMeisai';
    frmMeisai.hidPhase.value='1';
	xNumber=frmMeisai.hidRcdNumber.value;
	frmMeisai.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1,<%=ubound(agstrTblData,2)+1%>)==false){
		frmMeisai.selPage.value=frmMeisai.hidOldKensu.value;
		frmMeisai.hidRcdNumber.value=xNumber;
		return true;
	}
	parent.fraCommand.afDisOff();
}

//ページボタン押下時の更新フラグのセット
function afNextUpdateMsg(jFlg,jCnt)
{
    frmMeisai.action='meisai.asp';
    frmMeisai.target='fraMeisai';
	frmMeisai.hidKensakuHoukou.value=jFlg;
	frmMeisai.hidPhase.value=1;
	frmMeisai.submit();
	return;
}

//全選択解除
function Sentakukaisyo()
{
	//表示件数が1件のとき
	if (<%=ubound(agstrTblData,2)+1%>==1){
		if (document.frmMeisai.elements["chkSelect"].disabled==false){
			document.frmMeisai.elements["chkSelect"].checked = false;
		}	
	}else{
	//表示件数が複数件のとき
		for (i=0; i<<%=ubound(agstrTblData,2)+1%>;i++){
			if (document.frmMeisai.elements["chkSelect"][i].disabled==false){
				document.frmMeisai.elements["chkSelect"][i].checked = false;
			}
		}
	}
	
	//全件数が1件のとき
	if (<%=clng(aglngTotalData)%>==1){
		parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg.value=0;
	}else{
	//全件数が複数件のとき
		for (i=0; i<<%=clng(aglngTotalData)%>;i++){
			parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i].value=0;
		}
	}
}

//全選択
function Sentaku()
{
	//表示件数が1件のとき
	if (<%=ubound(agstrTblData,2)+1%>==1){
		if (document.frmMeisai.elements["chkSelect"].disabled==false){
			document.frmMeisai.elements["chkSelect"].checked = true;
		}	
	}else{
	//表示件数が複数件のとき
		for (i=0; i<<%=ubound(agstrTblData,2)+1%>;i++){
			if (document.frmMeisai.elements["chkSelect"][i].disabled==false){
				document.frmMeisai.elements["chkSelect"][i].checked = true;
			}
		}
	}
	
	//全件数が1件のとき
	if (<%=clng(aglngTotalData)%>==1){
		parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg.value=1;
	}else{
	//全件数が複数件のとき
		for (i=0; i<<%=clng(aglngTotalData)%>;i++){
			parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i].value=1;
		}
	}

}

//チェックフラグ更新
function fncUpdateHidChkFlg(apintCd,apintFlg)
{
	if (apintFlg==true){
		apintFlg=1;
	}else if (apintFlg==false){
		apintFlg=0;
	}
	
	//全件数が1件のとき
	if (<%=clng(aglngTotalData)%>==1){
		if (parent.fraKensakuJouken.document.frmKensakujyoken.hidCd.value ==apintCd){
			parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg.value=apintFlg;
		}
	}else{
	//全件数が複数件のとき
		for (i=0;i<<%=clng(aglngTotalData)%>;i++){
			if (parent.fraKensakuJouken.document.frmKensakujyoken.hidCd[i].value==apintCd){
				parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i].value=apintFlg;
				break
			}
		}
	}
}

//チェックボックス設定
function fncSetChk()
{
	
	//表示件数・全件数が1件のとき
	if (<%=ubound(agstrTblData,2)+1%>==1 && <%=aglngTotalData%>==1){		
		if (document.frmMeisai.elements["chkSelect"].value == parent.fraKensakuJouken.document.frmKensakujyoken.hidCd.value){
			if (parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg.value==1 && document.frmMeisai.elements["chkSelect"].disabled==false){
				document.frmMeisai.elements["chkSelect"].checked = true;
			}else{
				document.frmMeisai.elements["chkSelect"].checked = false;
			}
		}
	}
	
	//表示件数が1件全件数が複数件のとき
	if (<%=ubound(agstrTblData,2)+1%>==1 && <%=aglngTotalData%>!=1){
		for (i=0;i<<%=aglngTotalData%>;i++){
			if (document.frmMeisai.elements["chkSelect"].value == parent.fraKensakuJouken.document.frmKensakujyoken.hidCd[i].value){
				if (parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i].value==1 && document.frmMeisai.elements["chkSelect"].disabled==false){
					document.frmMeisai.elements["chkSelect"].checked = true;
				}else{
					document.frmMeisai.elements["chkSelect"].checked = false;
				}
				break
			}
		}
	}
	
	//表示件数・全件数が複数件のとき
	if (<%=ubound(agstrTblData,2)+1%>!=1 && <%=aglngTotalData%>!=1){
		for (i=0; i<<%=ubound(agstrTblData,2)+1%>;i++){
			for (i2=0;i2< <%=aglngTotalData%>;i2++){
				if (document.frmMeisai.elements["chkSelect"][i].value == parent.fraKensakuJouken.document.frmKensakujyoken.hidCd[i2].value){
					if (parent.fraKensakuJouken.document.frmKensakujyoken.hidChkFlg[i2].value==1 && document.frmMeisai.elements["chkSelect"][i].disabled==false){
						document.frmMeisai.elements["chkSelect"][i].checked = true;
					}else{
						document.frmMeisai.elements["chkSelect"][i].checked = false;
					}
					break
				}
				
			}
		}
	}
	
}

//店舗詳細画面へ遷移く(kensakujyouken.asp→meisai.aspへ)
function afTrans(xKigyouCd,xKigyouNm)
{
	frmMeisai.hidPhase.value=1;
	frmMeisai.hidTenpoFlg.value=1;
	frmMeisai.hidKigyouCd.value=xKigyouCd;
	frmMeisai.hidKigyouNm.value=xKigyouNm;
    frmMeisai.action='kensakujyouken.asp';
    frmMeisai.target='fraKensakuJouken';
	frmMeisai.submit();
	return;

}


//-->
</SCRIPT>

<%
end sub
%>