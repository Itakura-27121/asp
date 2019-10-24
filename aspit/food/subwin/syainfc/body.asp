<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngKigyoCd
	Dim aglngFCKigyoCd
	Dim aglngTenpoCd
	Dim agstrDate		    '本日日付
	Dim agstrBaseDate		'基準日
	Dim agstrTenpoKbn       '店舗区分
	Dim agKigyoAll			'企業未指定時の企業リスト
	
	aglngKigyoCd=Request("hidKigyoCd")
	aglngFCKigyoCd=Request("selKigyoList")
	aglngTenpoCd=Request("selTenpo")
	agstrDate=Request("hidDate")
	agstrBaseDate=Request("hidBaseDate")
	agstrTenpoKbn=Request("hidTenpoKbn")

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
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by M.Iiduka
'*            : Rev 16.4.5 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************

	Dim apintSyain_From		'検索条件(社員FROM)
	Dim apintSyain_To		'検索条件(社員TO)
	Dim apstrSyain_Nm		'検索条件(社員名称)
	Dim apstrSQL			'SQL文格納変数
	Dim xIdx

	if Request("txtFrom")="" then
		apintSyain_From = 0
	else
		apintSyain_From = ccur(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintSyain_To = 99999999
	else
		apintSyain_To = ccur(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrSyain_Nm = ""
	else
		apstrSyain_Nm = Request("txtKana")
	end if
	agKigyoAll = Split(request("selKigyoAll"), ",")
	
    If (Request("hidKensakuHoukou") = "0") Then
        'アクセスログの出力
        Call csWriteAccessLog("従業員検索")
    End If

	'SQL文
	apstrSQL = "SELECT WM_社員.社員CD,WM_社員.氏名 "
	apstrSQL = apstrSQL & ",CASE WHEN WM_社員.企業CD = " & aglngKigyoCd & " THEN 0 ELSE 1 END 自社ﾌﾗｸﾞ,WM_社員.企業CD "
	apstrSQL = apstrSQL & "FROM (SELECT 企業CD,CASE WHEN 新店舗開始日 >= '" & agstrDate & "' THEN 店舗CD ELSE 新店舗CD END 店舗CD,社員CD,氏名,入社年月日,退社年月日 FROM M_社員) WM_社員 "
	apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON WM_社員.企業CD = M_店舗.企業CD AND WM_社員.店舗CD = M_店舗.店舗CD "
	
	if CStr(Request("hidFlg")) = "3" then
		' SVR用
		apstrSQL = apstrSQL & " INNER JOIN M_SVR担当店舗"
		apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
		apstrSQL = apstrSQL & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd
		apstrSQL = apstrSQL & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LogonID") & "' "	
	end if
	
	'店舗選択有り
	if CStr(aglngTenpoCd) = "NOSELECT" then
		'企業選択無し
		if CStr(aglngFCKigyoCd) = "0" then
			' FCザー、企業選択なし
			apstrSQL = apstrSQL & " WHERE (" 
			For xIdx = 0 to UBound(agKigyoAll)
				if xIdx > 0 then
					apstrSQL = apstrSQL & " OR"
				end if
				apstrSQL = apstrSQL & " ("
				apstrSQL = apstrSQL & " WM_社員.企業CD = " & agKigyoAll(xIdx)		

				if aglngTenpoCd = "NOSELECT" then
					if CStr(aglngKigyoCd) <> CStr(agKigyoAll(xIdx)) then
						apstrSQL = apstrSQL & " AND WM_社員.店舗CD IN ("
						select case CStr(Request("hidFlg"))
						case "1"
							' FCジー用
							apstrSQL = apstrSQL & " SELECT 店舗CD FROM M_店舗 "
							apstrSQL = apstrSQL & " WHERE 企業CD = " & agKigyoAll(xIdx) & " AND FCｵｰﾅｰ企業CD = " & aglngKigyoCd & ") "

						case "2"
							' FCザー用
							apstrSQL = apstrSQL & " SELECT 店舗CD FROM M_店舗 "
							apstrSQL = apstrSQL & " WHERE 企業CD = " & agKigyoAll(xIdx) & " AND FCｻﾞｰ企業CD = " & aglngKigyoCd & ") "	
						end select
					end if
				else
					apstrSQL = apstrSQL & " AND WM_社員.店舗CD = " & right(aglngTenpoCd,4)
				end if	
				apstrSQL = apstrSQL & ")"
			Next
			apstrSQL = apstrSQL & " ) " 
		else
			if CStr(Request("hidFlg")) <> "3" then
				apstrSQL = apstrSQL & " WHERE WM_社員.企業CD = " & aglngFCKigyoCd 
			end if
			if CStr(aglngKigyoCd) <> CStr(aglngFCKigyoCd) then
				apstrSQL = apstrSQL & " AND WM_社員.店舗CD IN ("
				select case CStr(Request("hidFlg"))
				case "1"
					' FCジー用
					apstrSQL = apstrSQL & " SELECT 店舗CD FROM M_店舗 "
					apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngFCKigyoCd & " AND FCｵｰﾅｰ企業CD = " & aglngKigyoCd & ") "
				case "2"
					' FCザー用
					apstrSQL = apstrSQL & " SELECT 店舗CD FROM M_店舗 "
					apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngFCKigyoCd & " AND FCｻﾞｰ企業CD = " & aglngKigyoCd & ") "				
				end select
			end if
		end if
	else
		if CStr(Request("hidFlg")) = "3" then
			apstrSQL = apstrSQL  & " AND "
		else
			apstrSQL = apstrSQL  & " WHERE "
		end if
		apstrSQL = apstrSQL  & " right('0000000' +convert(varchar,M_店舗.企業CD),8)+"
		apstrSQL = apstrSQL  & " right('000' +convert(varchar,M_店舗.店舗CD),4) = '" & aglngTenpoCd & "'"	
	end if
	
	apstrSQL = apstrSQL & " AND WM_社員.社員CD >= " & apintSyain_From & " and WM_社員.社員CD <= " & apintSyain_To
	apstrSQL = apstrSQL & " AND WM_社員.入社年月日 <= '" & agstrDate & "' "
	apstrSQL = apstrSQL & " AND (WM_社員.退社年月日 >= '" & agstrDate & "' OR WM_社員.退社年月日 IS NULL OR WM_社員.退社年月日='') "

	if apstrSyain_Nm <> "" then
		apstrSQL = apstrSQL & " and WM_社員.氏名 like '%" & apstrSyain_Nm & "%'"
	end if
	
	Select Case CStr(agstrTenpoKbn)
	Case "0" '店舗
		apstrSQL = apstrSQL & "   AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		apstrSQL = apstrSQL & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		apstrSQL = apstrSQL & "   AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		apstrSQL = apstrSQL & "   AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	Case "4" '配送
		apstrSQL = apstrSQL & "   AND M_店舗.店舗区分 = 2 "		
	End Select

	apstrSQL = apstrSQL & " order by 3,4,1"
		
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML		
	case else
	'HTML文作成

        If (Request("hidKensakuHoukou") = "0") Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("従業員検索")
        End If

		call asEditHTML
	end select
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
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by M.Iiduka
'************************************************************************
	'HTML作成
	%>
	<body>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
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
		Call asKekkaTbl

		Call asEditBack
		%>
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
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext
		%>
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
		Call asKekkaTbl
		Call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iSyainCd,iSyainNm){
	var intSyainCd		//社員コード
	var strSyainNm		//社員名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字

	blnMutchFlg = false;
	intSyainCd = iSyainCd;
	strSyainNm = iSyainNm;
	
	parent.opener.document.<%= Request("hidstrCd") %>.value=intSyainCd;
	parent.opener.<%= Request("hidstrId") %>.innerText=strSyainNm;
	parent.opener.document.<%= Request("hidstrCd") %>.focus();
	parent.close();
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
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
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
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="55px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">氏名</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--社員CD-->
			<td width="55px" align="right"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></td>
			<!--社員名称-->
			<td width="200px"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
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
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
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
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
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
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asEditBack()
%>
		<form action="body.asp" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selKigyoList" value="<%=aglngFCKigyoCd%>">
		<input type="hidden" name="hidstrId" value="<%=Request("hidstrId")%>">
		<input type="hidden" name="hidstrCd" value="<%=Request("hidstrCd")%>">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidDate" value="<% = agstrDate %>">
		<input type="hidden" name="hidBaseDate" value="<% = agstrBaseDate %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agstrTenpoKbn %>">
		<input type="hidden" name="selKigyoAll"  value="<% = Request("selKigyoAll") %>">
		<input type="hidden" name="hidFlg"  value="<% = Request("hidFlg") %>">
		</form>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<form action="body.asp" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selKigyoList" value="<%=aglngFCKigyoCd%>">
		<input type="hidden" name="hidstrId" value="<%=Request("hidstrId")%>">
		<input type="hidden" name="hidstrCd" value="<%=Request("hidstrCd")%>">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidDate" value="<% = agstrDate %>">
		<input type="hidden" name="hidBaseDate" value="<% = agstrBaseDate %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agstrTenpoKbn %>">
		<input type="hidden" name="selKigyoAll"  value="<% = Request("selKigyoAll") %>">
		<input type="hidden" name="hidFlg"  value="<% = Request("hidFlg") %>">
		</form>
<%
End Sub
%>
