<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 企業食材マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

<%
	call csFuncChkSyokuzaiCd
%>

//検索範囲From＆Toのチェック
function afNyuryokuCHK()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>

	//入力テキストFROM
	if (csFuncChkSyokuzaiCd(document.frmSearch.txtFrom,'コード',true)==false){
		return false;
	}	
	//入力テキストTO
	if (csFuncChkSyokuzaiCd(document.frmSearch.txtTo,'コード',true)==false){
		return false;
	}	


	return true;
}

//企業食材マスタデータ選択時に仕入先CDをコマンド画面のフォーム(hidSiiresakiCd,hidDaibunruiCd)に送る
function asDataSend(apintSyokuzaiCd,apintHyojiKensu)
{
	//明細表示用
	frmMeisai.hdnSyokuzaiCd.value = apintSyokuzaiCd;
	//明細表示用
	frmMeisai.selHyoujiList.value = apintHyojiKensu;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

-->
</script>
</head>

<%
	call csSetCookie

	Dim agintFrom				'検索範囲From
	Dim agintTo					'検索範囲To
	Dim agstrSiiresakiData()	'検索結果データ
	Dim agstrDaibunruiData()	'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim agintRcdNum				'レコードナンバー
	Dim agintTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintIndx				'カウンタ
	Dim agintHyoujiKensu		'表示件数
	Dim agintSiiresakiCd		'仕入先CD
	Dim agintDaibunruiCd		'大分類コード
	Dim agstrSyokuzaiNm			'食材名称
	Dim agstrSql				'SQL文字列
	Dim agstrWhere				'WHERE文字列
	Dim agstrMsg				'メッセージ
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	agintHyoujiKensu = cint(Request("selHyoujiList"))

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		'仕入先検索
		'SQL文
		agstrSql = " SELECT" & _
				   " 仕入先CD" & _
				   ",仕入先略称" & _
				   " FROM M_企業仕入先" & _
			       " WHERE (企業CD=" & Session("wk_ComCD") & ")" & _
			       " ORDER BY 企業CD,仕入先CD"

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(agstrSql,agintTotalData,agstrSiiresakiData,True)

		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			agstrMsg = "仕入先"
			call asErrorHTML_DATA(SQL_DATA_NONE,"2")
			exit sub
		case SQL_NG
		'DBエラー時処理
			call asErrorHTML_DATA(SQL_NG,"2")
			exit sub
		case else
		'HTML文作成
			'検索データ総数設定
		end select

		'仕入先検索
		'SQL文
		agstrSql = " SELECT" & _
				   " 大分類CD" & _
				   ",大分類名称" & _
				   " FROM M_大分類" & _
			       " WHERE (企業CD=" & Session("wk_ComCD") & ")" & _
			       " ORDER BY 企業CD,大分類CD"

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(agstrSql,agintTotalData,agstrDaibunruiData,True)

		select case agintResultFlg
'		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			'agstrMsg = "大分類"
			'call asErrorHTML_DATA(SQL_DATA_NONE,"2")
			'exit sub
		case SQL_NG
		'DBエラー時処理
			call asErrorHTML_DATA(SQL_NG,"2")
			exit sub
		case else
		'HTML文作成
			'検索データ総数設定
			call asEditHTML_MasterData
		end select

		'HTML文作成
		%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13" style="text-align:right">
				～<br>
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="SyokuzaiSerchNM" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
			onclick=" if (afNyuryokuCHK()){
							asSetCookie(frmSearch.selHyoujiList.value);
							frmSearch.submit();
					   }" 
			id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>		
		
		</body>
		</html>

		<%
		exit sub
	end if
		
	'食材CD
	agintFrom = Request("txtFrom")
	if agintFrom="" then
		agintFrom = 0
	end if
	agintTo = Request("txtTo")
	if agintTo="" then
	'	agintTo = 9999999999999
	end if
	
	'初期検索範囲設定
	'仕入先CD
	if Request("selSiiresakiList")="NOSELECT" then
		agintSiiresakiCd = ""
	else
		agintSiiresakiCd = Request("selSiiresakiList")
	end if
		
	'大分類CD
	if Request("selDaibunruiList")="NOSELECT" then
		agintDaibunruiCd = ""
	else
		agintDaibunruiCd = Request("selDaibunruiList")
	end if

	'食材名称
	if Request("SyokuzaiSerchNM")="" then
		agstrSyokuzaiNm = ""
	else
		agstrSyokuzaiNm = Request("SyokuzaiSerchNM")
	end if
	
	'Where条件分作成
	
	'M_業者企業食材が完全でないものは表示しない
	agstrWhere = " (M_業者企業食材.業者食材名称 Is Not NULL OR M_業者企業食材.業者食材名称 <> '') AND" & _
				 " (M_業者企業食材.業者食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.業者食材ｶﾅ名称 <> '') AND" & _
				 " (M_業者企業食材.企業食材名称 Is Not NULL OR M_業者企業食材.企業食材名称 <> '') AND" & _
				 " (M_業者企業食材.企業食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.企業食材ｶﾅ名称 <> '') AND" & _
				 " (M_業者企業食材.業者食材CD Is Not NULL OR M_業者企業食材.業者食材CD <> '')"
	
	if agintSiiresakiCd <> "" then
			agstrWhere = agstrWhere &  " AND ((M_企業食材.企業CD = " & Session("wk_ComCD") & " AND" & _
						 "  M_業者企業食材.業者CD = " & agintSiiresakiCd & " AND" & _
						 "  M_業者企業食材.食材ID = M_企業食材.旧食材ID) OR" & _
						 " (M_企業食材.企業CD = " & Session("wk_ComCD") & " AND" & _
						 "  M_業者企業食材.業者CD = " & agintSiiresakiCd & " AND" & _
						 "  M_業者企業食材.食材ID = M_企業食材.新食材ID))"
	else
			agstrWhere = agstrWhere &  " AND (M_企業食材.企業CD = " & Session("wk_ComCD") & ")"
	end if

	'大分類CD
	if agintDaibunruiCd <> "" then
			agstrWhere = agstrWhere &  " AND (M_企業食材.大分類CD = " & agintDaibunruiCd & ")"
	end if


	'企業食材CDFROM
	agstrWhere = agstrWhere & " AND M_企業食材.企業食材CD >= '" & agintFrom & "'"   
	
	'企業食材CDTO
	if agintTo <> "" then		   
		agstrWhere = agstrWhere & _		   
			   " AND M_企業食材.企業食材CD <='" & agintTo & "'"
	end if		   

	'企業食材名称
	if agstrSyokuzaiNm <> "" then
		agstrWhere = agstrWhere & " AND M_企業食材.企業食材名称 LIKE '%" & agstrSyokuzaiNm & "%'" 
	end if
	
	'半製品は出さない(食材のみ)
	agstrWhere = agstrWhere & " AND M_企業食材.半製品区分=0"
	
	'SQL文
	agstrSql = " SELECT" & _
			   " M_企業食材.企業食材CD" & _
			   ",M_企業食材.企業食材名称" & _
			   ",M_企業食材.大分類CD" & _
			   ",M_大分類.大分類名称" & _
			   " FROM (M_企業食材 LEFT JOIN M_大分類 ON" & _
			   " (M_企業食材.大分類CD = M_大分類.大分類CD) AND" & _
			   " (M_企業食材.企業CD = M_大分類.企業CD)) LEFT JOIN M_業者企業食材 ON" & _
			   " (M_企業食材.旧食材ID = M_業者企業食材.食材ID) " & _
			   " WHERE " & agstrWhere & " " & _
			   " GROUP BY M_企業食材.企業食材CD,M_企業食材.企業食材名称" & _
			   ",M_企業食材.大分類CD,M_大分類.大分類名称" & _
			   " ORDER BY M_企業食材.大分類CD,M_企業食材.企業食材CD"

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(agstrSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),agintRcdNum,agintTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE,"1")
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML_DATA(SQL_DATA_DEL,"1")
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML_DATA(SQL_NG,"1")
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	'HTML作成
	Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
	Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agintResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="txtFrom" value="<% = agintFrom %>">
		<input type="hidden" name="txtTo" value="<% = agintTo %>">
		<input type="hidden" name="selSiiresakiList" value="<%=agintSiiresakiCd%>">
		<input type="hidden" name="selDaibunruiList" value="<%=agintDaibunruiCd%>">
		<input type="hidden" name="selHyoujiList" value="<%=agintHyoujiKensu%>">
		<input type="hidden" name="SyokuzaiSerchNM" value=<% = agstrSyokuzaiNm %>>
	</FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
dim apintIndx 
dim apintDaibunruiCd
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (agintTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action method="post" name="frmList">
	<tr>
		<td width="42%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="58%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材名称</font></td>
	</tr>
	<%
	 apintIndx = 0
	 apintDaibunruiCd=9999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintDaibunruiCd)<>clng(agstrTblData(2,apintIndx)) then
			apintDaibunruiCd=clng(agstrTblData(2,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
		<%'選択無しを入れる %>
		<%' if (isnull(agstrTblData(3,apintIndx))=true or agstrTblData(3,apintIndx)="") then %>
		<!--	<td  colspan=2>選択なし</td>-->
		<%' else %>
			<td  colspan=2><%=agstrTblData(3,apintIndx)%></td>
		<%' end if %>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--食材CD-->
			<td  align="right">
			<a href="javascript:asDataSend('<%=agstrTblData(0,apintIndx)%>',<%=CInt(agintHyoujiKensu)%>);frmMeisai.submit();"><% = agstrTblData(0,apintIndx) %></a></td>
			<!--食材名称-->
			<td>
			<a href="javascript:asDataSend('<%=agstrTblData(0,apintIndx)%>',<%=CInt(agintHyoujiKensu)%>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		end if
	Loop
	%>
	</form>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="6">
		<input type="hidden" name="hdnSyokuzaiCd" value=""> 
		<input type="hidden" name="selHyoujiList" value=""> 
		<input type="hidden" name="hdnprogID" value="GMF220">
	</form>
	</table>

	<%
end sub
%>

<%
Sub asEditHTML_MasterData()
'************************************************************************
'*  関数名　　: asEditHTML_MasterData
'*  版数　　　: 001
'*  機能概要　: 表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
dim i	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">食材検索</font></td>
	</tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiList" name="selHyoujiList" style="WIDTH:45px">
<%	for i=5 to 25 step 5
		if i=cint(agintHyoujiKensu) then
		%>
					<option value="<%=i%>" selected><%=i%></option>
		<%else%>
					<option value="<%=i%>"><%=i%></option>
		<%end if
		next%>
				</select>
				<font color="black">件</font>
			</td>
		</tr>

		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先<br>名称</font>
			</td>
			<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id=SiiresakiList" name="selSiiresakiList" style="WIDTH:160px" ALIGN="center">
				<option value="NOSELECT" selected >選択なし </option>
				<%
				 agintIndx = 0
				Do until agintIndx > ubound(agstrSiiresakiData,2)  
				%>
					<option value="<% = agstrSiiresakiData(0,agintIndx) %>"><% = agstrSiiresakiData(1,agintIndx) %></option>
				<%		
					 agintIndx = agintIndx + 1
				Loop
				%>
				</select>
			</td>
		</tr>

		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類<br>名称</font>
			</td>
			<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id="DaibunruiList" name="selDaibunruiList" style="WIDTH:160px" ALIGN="center">
				<option value="NOSELECT" selected >選択なし </option>
				<%
				 agintIndx = 0
				Do until agintIndx > agintTotalData-1  
				%>
					<option value="<% = agstrDaibunruiData(0,agintIndx) %>"><% = agstrDaibunruiData(1,agintIndx) %></option>
				<%		
					 agintIndx = agintIndx + 1
				Loop
				%>
				</select>
			</td>
		</tr>
<%
end sub
%>

<%
Sub asErrorHTML_DATA(aplngErr,apintFLG)
'************************************************************************
'*  関数名　　: Sub asNullHTML_Master() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrMsg

	if apintFLG = "1" then

		'HTML作成
		if aplngErr = SQL_DATA_NONE then
			apstrMsg = "検索データはありませんでした"
		else
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		end if
%>
		<body>
		<center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
		<p>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<INPUT type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		</FORM>	
		</center>
		</body>
		</html>
<%
	else
	
%>
	<script language="JavaScript">
	<!--
	function asErrorHTML_DATA(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした&HyojiFLG=1";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください&HyojiFLG=1";
		}
	}
	-->
	</script>
	<body onload="asErrorHTML_DATA(<%=aplngErr%>);">
	</body>
	</html>
<%	

	end if
		
end sub
%>

