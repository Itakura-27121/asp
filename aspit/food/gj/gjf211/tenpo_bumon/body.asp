<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agvalTblData_bmn()	'検索結果データ(部門)
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim agArrayTB
	Dim agArrayTenpocd()	'店舗コード(制御用)
	Dim agArrayBumoncd()	'部門コード(制御用)
	
	
	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
%>
	<body>
	</body>
	</html>
<%
End Sub
%>
<%
Sub asEditTable()

	Dim apintTenpo_From		'検索条件(店舗FROM)
	Dim apintTenpo_To		'検索条件(店舗TO)
	Dim apstrTenpo_Nm		'検索条件(店舗名称)
	Dim apstrSQL			'SQL文格納変数
	Dim xTenpo				'配送ｸﾞﾙｰﾌﾟ/ﾙｰﾄ選択有り時の店舗抽出用SQL
	Dim xIdx
	Dim xDate				'指定納品日
	Dim xTemp
	Dim xKensakuHoukou		'検索方向

	If Request("selTenpoBumon")<>"" Then
		agArrayTB = Split(Request("selTenpoBumon"),",")	'店舗コード(制御用)
		Redim agArrayTenpocd(Ubound(agArrayTB))
		Redim agArrayBumoncd(Ubound(agArrayTB))
		For xIdx = 0 To Ubound(agArrayTB)
			agArrayTenpocd(xIdx) = left(agArrayTB(xIdx),4)
			agArrayBumoncd(xIdx) = right(agArrayTB(xIdx),4)
		Next
	End If

	If Request("txtFrom")="" Then
		apintTenpo_From = 0
	Else
		apintTenpo_From = Cint(Request("txtFrom"))
	End If

	If Request("txtTo")="" Then
		apintTenpo_To = 9999
	Else
		apintTenpo_To = Cint(Request("txtTo"))
	End If
	apstrTenpo_Nm = Request("txtKana")
	xDate = format(Request("selBaseDate"),"yyyy/mm/dd")
	
	If Request("hidKensakuHoukou")<>"" Then
		xTemp = Split(Request("hidKensakuHoukou"),",")
		xKensakuHoukou = xTemp(0)
	Else
		xKensakuHoukou = 0
	End If
	
	'部門検索
	If Request("hidbumon") = "bumon" Then
	
		'SELECT
		apstrSQL = ""
		apstrSQL = apstrSQL & " SELECT"
		apstrSQL = apstrSQL & " M_部門.部門CD"
		apstrSQL = apstrSQL & ",M_部門.部門名称"
		'FROM
		apstrSQL = apstrSQL & " FROM M_部門"
		'WHERE
		apstrSQL = apstrSQL & " WHERE M_部門.企業CD = '" & Request("apstrKigyo") & "'"
		apstrSQL = apstrSQL & " AND M_部門.店舗CD = '" & Request("hidTenpocd") & "'"
		apstrSQL = apstrSQL & " AND M_部門.終了日付 > '" & Format(Now,"yyyy/mm/dd") & "'"
		'ORDER
		apstrSQL = apstrSQL & " ORDER BY M_部門.部門CD"

		'検索開始レコード位置設定
		agintRcdNum = Request("hidRcdNumber")
		'検索データの取得
		agintResultFlg = cfMkSearchTbl(apstrSQL,xKensakuHoukou,CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData_bmn,true)
		Select Case agintResultFlg
		Case SQL_DATA_NONE
			'データ無し処理
			Call asNullHTML
		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asDelHTML
		Case SQL_NG
		'DBエラー時の処理
			Call csOutputLogTxt(err.number, "asGetData(hedder.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gjf211")
			Call asErrorHTML
		Case Else
		'HTML文作成
			Call asEditHTML
		End Select	
	
	'店舗検索	
	Else	
		'SQL文（閉店店舗対応・指定食材と取引可能な店舗のみ抽出(取引終了日も加味)
		apstrSQL = ""
		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_店舗.店舗名称,max(M_部門.部門CD),M_店舗.FC区分 "
		apstrSQL = apstrSQL & " ,MAX(CASE WHEN ISNULL(VM_店舗仕入単価設定.企業CD, 0) = 0 THEN 0 ELSE 1  END) AS VM単価使用判断ﾌﾗｸﾞ "
		apstrSQL = apstrSQL & " ,MAX(CASE WHEN ISNULL(VM_店舗仕入単価設定.UP率,1) <> 1 THEN 0 ELSE CASE WHEN ISNULL(VM_店舗仕入単価設定.UP額,0) <> 0 THEN 1 ELSE 2 END END)  AS 適用区分 "
		apstrSQL = apstrSQL & " ,MAX(CASE WHEN ISNULL(VM_店舗仕入単価設定.UP率,1) <> 1 THEN (VM_店舗仕入単価設定.UP率 - 1) * 100 ELSE CASE WHEN ISNULL(VM_店舗仕入単価設定.UP額,0) <> 0 THEN VM_店舗仕入単価設定.UP額 ELSE 0 END END) AS 適用値 "
		apstrSQL = apstrSQL & " FROM M_店舗"
		apstrSQL = apstrSQL & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 仕入先CD=" & Session("WK_ComCd") & ") M_店舗仕入先選択"
		apstrSQL = apstrSQL & "    ON M_店舗.企業CD=M_店舗仕入先選択.企業CD"
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD=M_店舗仕入先選択.店舗CD"
		apstrSQL = apstrSQL & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 仕入先CD=" & Session("WK_ComCd") & ") M_仕入先営業所設定"
		apstrSQL = apstrSQL & "   ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		apstrSQL = apstrSQL & "  AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
		apstrSQL = apstrSQL & "  AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		apstrSQL = apstrSQL & " LEFT JOIN M_部門"
		apstrSQL = apstrSQL & "   ON M_部門.企業CD = M_店舗.企業CD"
		apstrSQL = apstrSQL & "  AND M_部門.店舗CD = M_店舗.店舗CD"
		apstrSQL = apstrSQL & "  AND M_部門.終了日付 > '" & Format(Now,"yyyy/mm/dd") & "'"
		apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細"
		apstrSQL = apstrSQL & "   ON M_店舗.企業CD = M_店舗詳細.企業CD"
		apstrSQL = apstrSQL & "  AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		apstrSQL = apstrSQL & " LEFT JOIN M_企業修正"
		apstrSQL = apstrSQL & "   ON M_店舗.企業CD = M_企業修正.企業CD"
		apstrSQL = apstrSQL & " INNER JOIN VM_企業店舗食材"
		apstrSQL = apstrSQL & "    ON (VM_企業店舗食材.企業CD=M_店舗.企業CD AND VM_企業店舗食材.店舗CD=M_店舗.店舗CD)"
		apstrSQL = apstrSQL & " LEFT JOIN VM_店舗仕入単価設定 "
		apstrSQL = apstrSQL & "   ON VM_店舗仕入単価設定.企業CD     = M_店舗.企業CD"
		apstrSQL = apstrSQL & "  AND VM_店舗仕入単価設定.店舗CD     = M_店舗.店舗CD"
		apstrSQL = apstrSQL & "  AND VM_店舗仕入単価設定.仕入先CD   = VM_企業店舗食材.仕入先CD"
		apstrSQL = apstrSQL & "  AND VM_店舗仕入単価設定.企業食材CD = VM_企業店舗食材.企業食材CD"
		apstrSQL = apstrSQL & "  AND VM_店舗仕入単価設定.開始日 <= '" & xDate & "'"
		apstrSQL = apstrSQL & "  AND VM_店舗仕入単価設定.終了日  > '" & xDate & "'"
		apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & Request("apstrKigyo")
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD >= " & apintTenpo_From
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD <= " & apintTenpo_To
		If apstrTenpo_Nm <> "" Then
			apstrSQL = apstrSQL & "   AND M_店舗.店舗名称 LIKE '%" & apstrTenpo_Nm & "%'"
		End If
		If Request("selEigyo")="0" Then
			apstrSQL = apstrSQL & "   AND M_仕入先営業所設定.仕入先CD Is Null"
		Else
			apstrSQL = apstrSQL & "   AND M_仕入先営業所設定.営業所CD = " & Request("selEigyo")
		End If
		apstrSQL = apstrSQL & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		apstrSQL = apstrSQL & "             ELSE '9999/99/99' END)>='" & xDate & "'"
		apstrSQL = apstrSQL & "   AND ((VM_企業店舗食材.新仕入先開始日>'" & xDate & "' AND IsNull(VM_企業店舗食材.取扱終了日,'0')>='" & xDate & "') "
		apstrSQL = apstrSQL & "    OR (VM_企業店舗食材.新仕入先開始日<='" & xDate & "' AND IsNull(VM_企業店舗食材.新取扱終了日,'0')>='" & xDate & "'))"
        apstrSQL = apstrSQL & "   AND VM_企業店舗食材.企業食材CD ='" & Request("selKSyokuzai") & "'"
        apstrSQL = apstrSQL & "   AND (CASE WHEN VM_企業店舗食材.新仕入先開始日>='" & xDate & "' THEN VM_企業店舗食材.仕入先CD ELSE VM_企業店舗食材.新仕入先CD END) = " & Session("WK_ComCd")
        If Request("selHaisoG") <> "NOSELECT" Then  '配送ﾙｰﾄｸﾞﾙｰﾌﾟ選択有り
            xTenpo = afGetTenpo()
            If xTenpo <> "" And (Request("selHaisoR") = "NOSELECT" Or Request("selHaisoR") <> "99999") Then
                apstrSQL = apstrSQL & "   AND M_店舗.店舗CD IN (" & xTenpo & ")"
            Elseif xTenpo <> "" And Request("selHaisoR") = "99999" Then
                apstrSQL = apstrSQL & "   AND M_店舗.店舗CD NOT IN (" & xTenpo & ")"
            End If
        End If
        apstrSQL = apstrSQL & " GROUP BY M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.FC区分 ORDER BY M_店舗.店舗CD"
						
		'検索開始レコード位置設定
		agintRcdNum = Request("hidRcdNumber")
		'検索データの取得
		agintResultFlg = cfMkSearchTbl(apstrSQL,xKensakuHoukou,CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)	'ｸﾞﾙｰﾌﾟ化
		Select Case agintResultFlg
		Case SQL_DATA_NONE
		'データ無し処理
			Call asNullHTML
		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asDelHTML
		Case SQL_NG
		'DBエラー時の処理
			Call csOutputLogTxt(err.number, "asGetData(hedder.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gjf211")
			Call asErrorHTML
		Case Else
		'HTML文作成
			Call asEditHTML
		End Select	
	End If	

End Sub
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
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
	'HTML作成
	%>
	<body>
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="reset" target="fraBody">
		<input type="hidden" name="hidbumon" value="bumon">
		<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">		
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="apstrKigyo" value="<% = Request("apstrKigyo") %>">
		<input type="hidden" name="hidTenpocd" value="">
		<input type="hidden" name="hidTenponm" value="">
		<input type="hidden" name="hidArraytenpocd" value="">
		<input type="hidden" name="hidArraybumoncd" value="">
		<input type="hidden" name="hidKensakuHoukou" value="">
		<input type="hidden" name="selEigyo" value="<%=Request("selEigyo")%>">	
		<input type="hidden" name="selHaisoG" value="<%=Request("selHaisoG")%>">	
		<input type="hidden" name="selHaisoR" value="<%=Request("selHaisoR")%>">	
		<input type="hidden" name="selBaseDate" value="<%=Request("selBaseDate")%>">
		<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">	
		<input type="hidden" name="hidTankaKbn" value="">
		<input type="hidden" name="selKSyokuzai" value="<%=Request("selKSyokuzai")%>">	
		<input type="hidden" name="VMTankaUseFlg" value="<%=Request("VMTankaUseFlg")%>">
		<input type="hidden" name="tenpoShokuzaiTanka" value="<%=Request("tenpoShokuzaiTanka")%>">
		<input type="hidden" name="tenpoShokuzaiTankaTekiyoKubun" value="<%=Request("tenpoShokuzaiTankaTekiyoKubun")%>">
		</form>		
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		%>

		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
	
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="apstrKigyo" value="<% = Request("apstrKigyo") %>">
		<input type="hidden" name="selEigyo" value="<%=Request("selEigyo")%>">	
		<input type="hidden" name="selHaisoG" value="<%=Request("selHaisoG")%>">	
		<input type="hidden" name="selHaisoR" value="<%=Request("selHaisoR")%>">	
		<input type="hidden" name="selBaseDate" value="<%=Request("selBaseDate")%>">	
		<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">	
		<input type="hidden" name="selKSyokuzai" value="<%=Request("selKSyokuzai")%>">	
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="apstrKigyo" value="<% = Request("apstrKigyo") %>">
		<input type="hidden" name="selEigyo" value="<%=Request("selEigyo")%>">	
		<input type="hidden" name="selHaisoG" value="<%=Request("selHaisoG")%>">	
		<input type="hidden" name="selHaisoR" value="<%=Request("selHaisoR")%>">	
		<input type="hidden" name="selBaseDate" value="<%=Request("selBaseDate")%>">	
		<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">	
		<input type="hidden" name="selKSyokuzai" value="<%=Request("selKSyokuzai")%>">	
		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="apstrKigyo" value="<% = Request("apstrKigyo") %>">
		<input type="hidden" name="selEigyo" value="<%=Request("selEigyo")%>">	
		<input type="hidden" name="selHaisoG" value="<%=Request("selHaisoG")%>">	
		<input type="hidden" name="selHaisoR" value="<%=Request("selHaisoR")%>">	
		<input type="hidden" name="selBaseDate" value="<%=Request("selBaseDate")%>">	
		<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">	
		<input type="hidden" name="selKSyokuzai" value="<%=Request("selKSyokuzai")%>">	
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="apstrKigyo" value="<% = Request("apstrKigyo") %>">
		<input type="hidden" name="selEigyo" value="<%=Request("selEigyo")%>">	
		<input type="hidden" name="selHaisoG" value="<%=Request("selHaisoG")%>">	
		<input type="hidden" name="selHaisoR" value="<%=Request("selHaisoR")%>">	
		<input type="hidden" name="selBaseDate" value="<%=Request("selBaseDate")%>">	
		<input type="hidden" name="selTenpoBumon" value="<%=Request("selTenpoBumon")%>">	
		<input type="hidden" name="selKSyokuzai" value="<%=Request("selKSyokuzai")%>">	
		</form>
		</body>
		</html>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iTenpoCd,iTenpoNm,iBumon, iTankaKbn, iRecNumber){
	var intTenpoCd		//店舗コード
	var strTenpoNm		//店舗名称
	var strBumon		//部門
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
	intTenpoCd = iTenpoCd;
	strTenpoNm = iTenpoNm;
	strBumon = iBumon;

    // 2重クリックを防止するためクリックされた店舗はフラグを立て、フラグが立っている店舗は処理を抜ける
	if (parent.fraBody.document.getElementsByName("tenpoSelectedFlg_" + iTenpoCd)[0].value == "1") {
	    return;
	}
	parent.fraBody.document.getElementsByName("tenpoSelectedFlg_" + iTenpoCd)[0].value = "1"


	if (strBumon == "") {
	    GyoTuika(iTenpoCd, iTenpoNm, '0', '', iTenpoNm, iTankaKbn);
	    //適用区分と店舗売価の反映用hidden値にセット
	    parent.opener.document.getElementsByName("hidVMTankaUseFlg_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("VMTankaUseFlg_" + iTenpoCd)[0].value;
	    if (parent.fraBody.document.getElementsByName("VMTankaUseFlg_" + iTenpoCd)[0].value == "1") {
	        parent.opener.document.getElementsByName("hidTekiyoChi_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTanka_" + iTenpoCd)[0].value;
	        parent.opener.document.getElementsByName("hidTekiyoKbn_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTankaTekiyoKubun_" + iTenpoCd)[0].value;
	    }
		parent.fraBottom.document.frmBottom.btnSerch.value = "検索"
		parent.opener.afNewLineSet();		//明細側の関数呼び出し
		reset.hidTenpocd.value = iTenpoCd
		reset.hidArraytenpocd.value = iTenpoCd
		reset.hidArraybumoncd.value = iBumon
		reset.hidbumon.value = ''
		reset.hidTankaKbn.value = iTankaKbn
		reset.hidRcdNumber.value = iRecNumber
		reset.submit();
	}else{
		parent.fraBottom.document.frmBottom.btnSerch.value = "戻る"
		reset.hidTenpocd.value = iTenpoCd
		reset.hidTenponm.value = iTenpoNm
		reset.hidTankaKbn.value = iTankaKbn
		reset.hidRcdNumber.value = iRecNumber
		reset.VMTankaUseFlg.value = parent.fraBody.document.getElementsByName("VMTankaUseFlg_" + iTenpoCd)[0].value;
		reset.tenpoShokuzaiTanka.value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTanka_" + iTenpoCd)[0].value;
		reset.tenpoShokuzaiTankaTekiyoKubun.value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTankaTekiyoKubun_" + iTenpoCd)[0].value;
		reset.submit();
	} 

}

function fncSetValue_end(iTenpoCd,iTenpoNm,iBumoncd,iBumonnm,ihidTenpoNm,ihidTankaKbn,iRecNumber){
	var intTenpoCd		//店舗コード
	var strTenpoNm		//店舗名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字


	blnMutchFlg = false;
	intTenpoCd = iTenpoCd;
	strTenpoNm = iTenpoNm;

	GyoTuika(iTenpoCd, iTenpoNm, iBumoncd, iBumonnm, ihidTenpoNm, ihidTankaKbn);
    //適用区分と店舗売価の反映用hidden値にセット
	parent.opener.document.getElementsByName("hidVMTankaUseFlg_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("VMTankaUseFlg")[0].value;
	if (parent.fraBody.document.getElementsByName("VMTankaUseFlg")[0].value == "1") {
	    parent.opener.document.getElementsByName("hidTekiyoChi_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTanka")[0].value;
	    parent.opener.document.getElementsByName("hidTekiyoKbn_" + iTenpoCd)[0].value = parent.fraBody.document.getElementsByName("tenpoShokuzaiTankaTekiyoKubun")[0].value;
	}
	parent.fraBottom.document.frmBottom.btnSerch.value = "検索"
	parent.opener.afNewLineSet();		//明細側の関数呼び出し
	reset.hidTenpocd.value = iTenpoCd		
	reset.hidArraytenpocd.value = iTenpoCd
	reset.hidArraybumoncd.value = iBumoncd
	reset.hidbumon.value = ''
	reset.hidTankaKbn.value = ihidTankaKbn
	reset.hidRcdNumber.value = iRecNumber
	reset.submit();
}

function GyoTuika(apstrTenpo,apstrTenponame,iBumoncd,iBumonnm,ihidTenpoNm,ihidTankaKbn){
var xGyo="";	//行カウント
var xStr="";
var i;

	var intTenpoCd		//店舗コード
	intTenpoCd
	
	//meisai.aspのhiddenに選択店舗・部門を渡す処理追加
	var xIdx
	xIdx = apstrTenpo.length
	while (xIdx < 4) {
		apstrTenpo = '0' + apstrTenpo
		xIdx++;
	}
	xIdx = iBumoncd.length
	while (xIdx < 4) {
		iBumoncd = '0' + iBumoncd
		xIdx++;
	}
	if (parent.opener.document.frmMeisai.selTenpoBumon.value=='') {
		parent.opener.document.frmMeisai.selTenpoBumon.value = apstrTenpo + iBumoncd;	
	} else {
		parent.opener.document.frmMeisai.selTenpoBumon.value = parent.opener.document.frmMeisai.selTenpoBumon.value + ',' + apstrTenpo + iBumoncd;	//meisai.aspのhiddenに選択店舗・部門を渡す
	}
	document.reset.selTenpoBumon.value = parent.opener.document.frmMeisai.selTenpoBumon.value
	parent.fraHed.document.frmSearch.selTenpoBumon.value = parent.opener.document.frmMeisai.selTenpoBumon.value	
	
	parent.opener.document.getElementById("Meisaitbl").style.backgroundColor='Cornsilk';
	parent.opener.document.frmMeisai.hidKensu.value = Number(parent.opener.document.frmMeisai.hidKensu.value) + 1

	var xtable = parent.opener.document.getElementById("Meisaitbl");
	
	//行追加
	
	var xRow_count = xtable.rows.length;

	var xTr = xtable.insertRow(xRow_count);

	agintCnt = xRow_count-1;
	//列追加
	//--店舗コード
	var xTd = xTr.insertCell(0);
	var xStr
	xStr = "<label><font bgcolor='#0033CC'>" + Number(apstrTenpo) + "</font></label>";
    xStr = xStr + "<input type='hidden' name='hidtenpocd' value='" + apstrTenpo + "'>";
    xStr = xStr + "<input type='hidden' name='hidtenponm' value='" + ihidTenpoNm + "'>";
    xStr = xStr + "<input type='hidden' name='hidbumoncd' value='" + iBumoncd + "'>";
    xStr = xStr + "<input type='hidden' name='hidbumonnm' value='" + iBumonnm + "'>";
    xStr = xStr + "<input type='hidden' name='hidFckbn' value='" + ihidTankaKbn + "'>";

    //行番号は初期値
    xStr = xStr + "<input type='hidden' name='hiddenpyono' value='0'>" 
	xTd.innerHTML = "<font style='WIDTH:100%;text-align:right;'>" + xStr + "</font>";

	//--店舗・部門名
	var xTd = xTr.insertCell(1); 
	xTd.innerHTML = apstrTenponame;

	//伝票番号
	var xTd = xTr.insertCell(2); 
	xTd.innerHTML = "<font style='WIDTH:100%;text-align:right;'></font>";

	//受注数	
	var xTd = xTr.insertCell(3); 
	xTd.innerHTML = "<font style='WIDTH:100%;text-align:right;'>0</font>";
	
	//出荷数量
	var xTd = xTr.insertCell(4); 
	xTd.innerHTML = "<input type='text' name='txtHacchuryo' style='WIDTH:100%;text-align:right;' onblur='afSetKeisan(Number(" + agintCnt + "));asSetKingakuToZero(Number(" + agintCnt + "));afTotalShukkaKeisan(Number(" + agintCnt + "));' onkeydown='afEnterMove(Number(" + agintCnt + "))' maxlength='13' onfocus='this.select();'><input type='hidden' name='hidSyukkaSu'>";
	
	//単価
	var xTd = xTr.insertCell(5); 
	xTd.innerHTML = "<input type='text' name='txtTanka' style='WIDTH:100%;text-align:right;' onblur='afTankaSet(Number(" + agintCnt + "));afSetKeisan(Number(" + agintCnt + "));asSetKingakuToZero(Number(" + agintCnt + "));' maxlength='12' onfocus='this.select();'><input type='hidden' name='hidTanka'><input type='hidden' name='hidMotoTanka'>";

	//ﾏｽﾀ単価
	var xTd = xTr.insertCell(6); 
	xTd.innerHTML = "<font id='fntMstTanka' style='WIDTH:100%;text-align:right;'>0</font><input type='hidden' name='hidTxtMstTanka'>";

	//金額
	var xTd = xTr.insertCell(7); 
	xTd.innerHTML = "<font id='fntKingaku' style='WIDTH:100%;text-align:right;'>0</font><input type='hidden' name='hidKingaku'>";
	
	//店舗単価
	var xTd = xTr.insertCell(8);	//店舗単価適用区分を加味
	if (ihidTankaKbn=='1') {
		xTd.innerHTML = "<font id='fntTenpoTanka'></font><input type='text' name='txtTanka_tenpo' style='WIDTH:100%;text-align:right;' onblur='afTenpoTankaSet(Number(" + agintCnt + "));asSetKingakuToZero(Number(" + agintCnt + "));' maxlength='12' onfocus='this.select();'><input type='hidden' name='hidTanka_tenpo'><input type='hidden' name='hidTenMotoTanka'>";
	} else {
		xTd.innerHTML = "<font id='fntTenpoTanka' style='WIDTH:100%;text-align:right;'></font><input type='hidden' name='txtTanka_tenpo'><input type='hidden' name='hidTanka_tenpo'><input type='hidden' name='hidTenMotoTanka'>";		
	}

	//ﾏｽﾀ店舗単価
	var xTd = xTr.insertCell(9); 
	xTd.innerHTML = "<font id='fntMstTenpoTanka' style='WIDTH:100%;text-align:right;'>0</font><input type='hidden' id='hidTxtMstTenpoTanka_" + Number(apstrTenpo) + "' name='hidTxtMstTenpoTanka'>";

	//店舗金額
	var xTd = xTr.insertCell(10); 
	xTd.innerHTML  = "<font id='fntKingaku_tenpo' style='WIDTH:100%;text-align:right;'>0</font><input type='hidden' name='hidKingaku_tenpo'>";
	xTd.innerHTML += "<input type='hidden' name='hidVMTankaUseFlg_" + Number(apstrTenpo) + "'><input type='hidden' name='hidTekiyoKbn_" + Number(apstrTenpo) + "'><input type='hidden' name='hidTekiyoChi_" + Number(apstrTenpo) + "'>";
}

//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
Dim apintIndex
	%>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="100%" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<%
	If Request("hidbumon") = "bumon" Then
	%>
		<td width="70px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">部門コード</font></td>
		<td  height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">部門名称</font></td>
	<%
	Else
	%>
		<td width="70px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		<td  height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
	<%
	End If	
	%>
	</tr>
	
	<%
	Dim xCnt
	Dim xIdx
	Dim xTenpoCD
	Dim xBumonCD
	Dim xFlg

	If Request("hidbumon") = "bumon" Then
	%>		
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData_bmn,2) 
		xFlg = true
		if Request("selTenpoBumon")<>"" then
			for xIdx = 0 to ubound(agArrayBumoncd)
				if clng(Request("hidTenpocd")) = clng(agArrayTenpocd(xIdx)) and clng(agvalTblData_bmn(0,apintIndex)) = clng(agArrayBumoncd(xIdx)) then
					xFlg = false
					exit for
				end if		
			next
		end if
	%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
		<% if xFlg = true then %>
			<!--部門CD-->
			<td width="70px" align="right"><a href="javascript:fncSetValue_end('<%=Request("hidTenpocd")%>','<%=Request("hidTenponm")%>(<%=agvalTblData_bmn(1,apintIndex)%>)','<%=agvalTblData_bmn(0,apintIndex)%>','<%=agvalTblData_bmn(1,apintIndex)%>','<%=Request("hidTenponm")%>','<%=Request("hidTankaKbn")%>','<%=Request("hidRcdNumber")%>');"><% = clng(right(agvalTblData_bmn(0,apintIndex),4)) %></a></td>
			<!--部門名称-->
			<td ><a href="javascript:fncSetValue_end('<%=Request("hidTenpocd")%>','<%=Request("hidTenponm")%>(<%=agvalTblData_bmn(1,apintIndex)%>)','<%=agvalTblData_bmn(0,apintIndex)%>','<%=agvalTblData_bmn(1,apintIndex)%>','<%=Request("hidTenponm")%>','<%=Request("hidTankaKbn")%>','<%=Request("hidRcdNumber")%>');"><% = agvalTblData_bmn(1,apintIndex) %></a></td>
		<% else %>
			<!--部門CD-->
			<td width="70px" align="right"><% = clng(right(agvalTblData_bmn(0,apintIndex),4)) %></td>
			<!--部門名称-->
			<td ><% = agvalTblData_bmn(1,apintIndex) %></td>		
		<% end if %>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	
	<%
	Else
	%>	
	
	<%
	apintIndex = 0
	xTenpoCD = 0
	xBumonCD = 0
	Do until apintIndex> ubound(agvalTblData,2) 
	%>
	<%
		xFlg = 0
		if Request("selTenpoBumon")<>"" then
			for xIdx = 0 to ubound(agArrayTenpocd)
				if clng(agvalTblData(0,apintIndex)) = clng(agArrayTenpocd(xIdx)) then
					if Isnull(agvalTblData(2,apintIndex)) and clng(agArrayBumoncd(xIdx)) = 0 then
						xFlg = 1
						exit for
					end if
				end if		
			next
		end if
		if clng(xTenpoCD) = clng(agvalTblData(0,apintIndex)) then 
			xFlg = 2
		end if
	%>
		<% if xFlg = 0 then %>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--店舗CD-->
			<td width="70px" align="right"><a href="javascript:fncSetValue('<%=agvalTblData(0,apintIndex)%>','<%=agvalTblData(1,apintIndex)%>','<%=agvalTblData(2,apintIndex)%>','<%=agvalTblData(3,apintIndex)%>','<%=Request("hidRcdNumber")%>');"><% = clng(right(agvalTblData(0,apintIndex),4)) %></a></td>
			<!--店舗名称-->
			<td >
                <a href="javascript:fncSetValue('<%=clng(right(agvalTblData(0,apintIndex),4))%>','<%=agvalTblData(1,apintIndex)%>','<%=agvalTblData(2,apintIndex)%>','<%=agvalTblData(3,apintIndex)%>','<%=Request("hidRcdNumber")%>');"><%=agvalTblData(1,apintIndex)%></a>
                <input type="hidden" name="tenpoSelectedFlg_<%=clng(right(agvalTblData(0,apintIndex),4))%>" value="0" />
                <input type="hidden" name="VMTankaUseFlg_<%=clng(right(agvalTblData(0,apintIndex),4))%>" value="<%=agvalTblData(4,apintIndex)%>" />
                <input type="hidden" name="tenpoShokuzaiTankaTekiyoKubun_<%=clng(right(agvalTblData(0,apintIndex),4))%>" value="<%=agvalTblData(5,apintIndex)%>" />
                <input type="hidden" name="tenpoShokuzaiTanka_<%=clng(right(agvalTblData(0,apintIndex),4))%>" value="<%=agvalTblData(6,apintIndex)%>" />
            </td>
			<% xTenpoCD = clng(agvalTblData(0,apintIndex)) %>
		</tr>
		<% elseif xFlg = 1 then %>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--店舗CD-->
			<td width="70px" align="right"><% = clng(right(agvalTblData(0,apintIndex),4)) %></td>
			<!--店舗名称-->
			<td ><%=agvalTblData(1,apintIndex)%></td>		
			<% xTenpoCD = clng(agvalTblData(0,apintIndex)) %>
		</tr>
		<% end if %>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>	
	
	<%
	End If	
	%>	
		
	</table>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています。<br>
	検索をやり直してください。</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<BR>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 配送グループ/ルート選択時の店舗抽出
'*  引数　　　: 無し
'*  戻り値　　: 店舗CD(カンマ区切り)
'*  備考　　　:
'*  更新履歴　: 2009/03/20 Ver 001 版数を001とする  by 土井
'************************************************************************
	Dim xSql
    Dim xTemp
    Dim xTempData()
	Dim xIdx
	
	afGetTenpo = ""

    xSql = "SELECT M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ "
    xSql = xSql & "INNER JOIN M_配送ﾙｰﾄ設定 ON (M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD=M_配送ﾙｰﾄ設定.仕入先CD "
    xSql = xSql & "AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD=M_配送ﾙｰﾄ設定.営業所CD AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD=M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD) "
    if Request("selHaisoG") <> "0" then		'配送ﾙｰﾄｸﾞﾙｰﾌﾟ <> 未設定 の場合
		xSql = xSql & "INNER JOIN M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ ON (M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD=M_配送ﾙｰﾄ設定.仕入先CD "
		xSql = xSql & "AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD=M_配送ﾙｰﾄ設定.営業所CD AND M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD) "
    end if
    xSql = xSql & "Where M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD = " & Session("WK_ComCd") & " "
    xSql = xSql & "AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = " & Request("selEigyo") & " "
    xSql = xSql & "AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & Request("selHaisoG")
    If Request("selHaisoR") <> "NOSELECT" and Request("selHaisoR") <> "99999" Then     '配送ﾙｰﾄ選択有り
        xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD = " & Request("selHaisoR")		
    End If

	select case cfMkArraySearchData(xSql,xTemp,xTempData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetTenpo(body.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gjf211")
		exit function
	case SQL_DATA_NONE
	'存在しない場合
		exit function
	end select

    For xIdx = 0 To UBound(xTempData, 2)
        If xIdx = 0 Then
            afGetTenpo = xTempData(0, xIdx)
        Else
            afGetTenpo = afGetTenpo & "," & xTempData(0, xIdx)
        End If
    Next
		
End function
%>
