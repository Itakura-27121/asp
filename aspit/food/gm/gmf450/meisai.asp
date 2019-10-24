<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
<%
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
	Dim aglngGyosya					'業者コード
	Dim agstrFrom					'日付FROM
	Dim agstrTo						'日付To
	Dim agintPhase					'フェーズ
	Dim aglngSyokuzaiCd				'食材コード
	Dim agstrSql					'SQL文字列
	Dim agstrMsg					'メッセージ
	Dim agstrColor					'明細色
		
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

/*********検索実行後のコマンド画面の変更処理(検索データ有り)*************/
function CommandRedrawOK(aplngKigyo,aplngGyotai)
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
}

-->
</script>
<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'変数にセット
	call asDataSet

	'明細表示
	call asMeisaiHTML	

End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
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

	'企業コード
	aglngKigyo = Request("selKigyoList")
	
	'業者コード
	aglngGyosya = Session("wk_ComCD")

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'フェーズ
	agintPhase = Request("hidPhase")

	'日付
	if Request("hidFrom") = "" then
		agstrFrom   = Request("TaishoFrom_Year") _
						   & "/" & Right("00" & Request("TaishoFrom_Month"),2) _
						   & "/" & Right("00" & Request("TaishoFrom_Day"),2)
	else
		agstrFrom   = Request("hidFrom")
	end if

	if Request("hidTo") = "" then
		agstrTo   = Request("TaishoTo_Year") _
						   & "/" & Right("00" & Request("TaishoTo_Month"),2) _
						   & "/" & Right("00" & Request("TaishoTo_Day"),2)
	else
		agstrTo   = Request("hidTo")
	end if
	
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrSql 
	Dim apstrWhere

	'SQL作成
	apstrSql = " SELECT" & _
			   " M_業者企業食材.登録日付" & _
			   ",M_業者企業食材.修正日付" & _
			   ",M_業者企業食材.企業反映日付" & _
			   ",M_業者企業食材.業者食材CD" & _
			   ",M_業者企業食材.業者食材名称" & _
			   ",M_業者企業食材.規格" & _
			   ",M_業者企業食材.業者新単価開始日" & _
			   ",M_業者企業食材.業者本部旧売価" & _
			   ",M_業者企業食材.業者本部新売価" & _
			   ",M_業者企業食材.業者店舗旧売価" & _
			   ",M_業者企業食材.業者店舗新売価" & _
			   ",M_業者企業食材.新単価開始日" & _
			   ",M_業者企業食材.本部旧売価" & _
			   ",M_業者企業食材.本部新売価" & _
			   ",M_業者企業食材.店舗旧売価" & _
			   ",M_業者企業食材.店舗新売価" & _
			   " FROM M_業者企業食材"

	Select Case agintPhase
	'全件
	Case "1"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.業者CD=" & aglngGyosya & ") AND" & _
				   " (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " ((((M_業者企業食材.修正日付 Is Null) OR (M_業者企業食材.修正日付 = '')) AND" & _
				   " (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "'))" & _
				   " OR" & _
				   " (((M_業者企業食材.修正日付 Is Not Null) OR (M_業者企業食材.修正日付 <> '')) AND" & _
				   " (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')))"
	'*****************
	'	処理済分
	'*****************
	'登録日付・修正日付が対象期間内のもの
	'①修正がまだされていないとき
	'　企業反映日付>=登録日付のもの
	'②修正されているとき
	'　企業反映日付>=修正日付のもの
	Case "2"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.業者CD=" & aglngGyosya & ") AND" & _
				   " (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " (((((M_業者企業食材.修正日付 Is Null) OR (M_業者企業食材.修正日付 = '')) AND" & _
				   " (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')) AND" & _
				   " (M_業者企業食材.登録日付<=M_業者企業食材.企業反映日付))" & _
				   " OR" & _
				   " ((((M_業者企業食材.修正日付 Is Not Null) OR (M_業者企業食材.修正日付 <> '')) AND" & _
				   " (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')) AND" & _
				   " (M_業者企業食材.修正日付<=M_業者企業食材.企業反映日付)))"
	'*****************
	'	未処理分
	'*****************
	'登録日付・修正日付が対象期間内のもの
	'①修正がまだされていないとき
	'　企業反映日付<登録日付のもの
	'②修正されているとき
	'　企業反映日付<修正日付のもの
	'③企業反映日付がNULLのもの
	Case "3"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.業者CD=" & aglngGyosya & ") AND" & _
				   " (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " ((((M_業者企業食材.修正日付 Is Null) OR (M_業者企業食材.修正日付 = '')) AND" & _ 
				   " (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')) AND" & _
				   " ((M_業者企業食材.企業反映日付 Is Null) OR" & _ 
			       " (M_業者企業食材.登録日付>M_業者企業食材.企業反映日付))" & _ 
				   " OR" & _
				   " (((M_業者企業食材.修正日付 Is Not Null) OR (M_業者企業食材.修正日付 <> '')) AND" & _ 
				   " (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')) AND" & _
				   " ((M_業者企業食材.企業反映日付 Is Null) OR" & _ 
			       " (M_業者企業食材.修正日付>M_業者企業食材.企業反映日付)))"
	End Select
 
	apstrSql = apstrSql & " ORDER BY M_業者企業食材.業者食材CD"

	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoukou, _
									Cint(agintHyoujiKensu),agintRcdNum, _
									aglngTotalData,agstrTblData,True)


	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	


End sub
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
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************
	'HTML作成
	
	%>
	
	<BODY>

	<FORM action="meisai.asp" method="post" name="frmKousin" target="fraMeisai">

	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=740>
		<TR>

			<TD width=20% >　</TD>
			<TD width=60% align=center>

	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	'最初のページのときの処理
	case BUTTON_NONE,BUTTON_NEXT
	%>
	
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=45% align=right>　
					<LABEL style="WIDTH:200px" width=200>
					</LABEL>
				</TD>

	<%
	'途中のページのときの処理
	'最後のページのときの処理
	case BUTTON_BACK,BUTTON_BOTH
	%>

		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=45% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="frmKousin.hidKensakuHoukou.value=2;
								 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 								 frmKousin.submit();">

				</TD>

	<%	
	end select
	%>

	<TD width=20% align=center>
		<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
			   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
			   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<TR>		
				<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
					<FONT color=white>件数：</FONT>
					<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
					<FONT color=white>件（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）
					</FONT>
				</TD>
				</TR>	
		</TABLE>	
	</TD>
						
	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
		<TD width=50% align=left>
			<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px"
			onclick="frmKousin.hidKensakuHoukou.value=1;
					 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 					 frmKousin.submit();">
		</TD>
	<%
	else	
	%>
		<TD width=50% align=left></TD>
	<%
	end if	
	%>

		</TR>
	</TABLE>			

	<%
	call asKekkaTbl	
	
	%>

	</TD>
	</TR>
	</table>		

	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintCounter		'ループカウンタ
	Dim apstrHenko			'変更			
	Dim apstrMode			'モード	
	Dim apHONBU_COLOR		'本部単価の行の色
	Dim apHONBU_NEW_COLOR	'本部新単価の行の色
	Dim apTENPO_COLOR		'店舗単価の行の色
	Dim apTENPO_NEW_COLOR	'店舗新単価の行の色
	Dim apHONBU_COLOR_G		'本部単価の行の色
	Dim apHONBU_NEW_COLOR_G	'本部新単価の行の色
	Dim apTENPO_COLOR_G		'店舗単価の行の色
	Dim apTENPO_NEW_COLOR_G	'店舗新単価の行の色

	%>

	<TABLE WIDTH="740px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>

		<tr>
			<td noWrap width="35px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center" Rowspan="2"><font color="white">ﾓｰﾄﾞ</font>
			</td>
			<td noWrap width="65px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">変更日</font>
			</td>
			<td noWrap width="250px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center" colspan="2"><font color="white">食材名</font>
			</td>
			<td noWrap width="390px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center" colspan="5"><font color="white">上段:自社　下段:企業</font>
			</td>
		</tr>
		<tr>	
			<td noWrap width="65px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">更新日</font>
			</td>
			<td noWrap width="100px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">食材コード</font>
			</td>
			<td noWrap width="150px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">規格</font>
			</td>
			<td noWrap width="79px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">単価開始日</font>
			</td>
			<td noWrap width="79px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">本部単価</font>
			</td>
			<td noWrap width="79px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">本部新単価</font>
			</td>
			<td noWrap width="79px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗単価</font>
			</td>
			<td noWrap width="79px" height="15px" bgcolor=<% = MASTER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗新単価</font>
			</td>
		</tr>
<%

		for apintCounter = 0 to ubound(agstrTblData,2)
			
			'モードを設定
			'if (agstrTblData(2,apintCounter) = "") or _
			'	(isnull(agstrTblData(2,apintCounter)) = true) then
			'	apstrMode = "新規"
			'else
			'	apstrMode = "更新"
			'end if

			'変更日を設定
			if (agstrTblData(1,apintCounter) = "") or _
				(isnull(agstrTblData(1,apintCounter)) = true) then
				apstrHenko = cfSetSpace(left(agstrTblData(0,apintCounter),10))
			else
				apstrHenko = cfSetSpace(left(agstrTblData(1,apintCounter),10))
			end if
			
'			if (agstrTblData(2,apintCounter) >= agstrTblData(1,apintCounter)) then

			'***************************************************************
			'	企業反映日付が入っていないとき
			'	修正日付が入っていないとき、登録日付と企業反映日付を判断
			'	修正日付が入っているとき、修正日付と企業反映日付を判断
			'***************************************************************

			if (cfSetSpace(agstrTblData(2,apintCounter))<>"　") then
				if ((isnull(agstrTblData(1,apintCounter))=true or agstrTblData(1,apintCounter) = "") and _
						(agstrTblData(2,apintCounter)>=agstrTblData(0,apintCounter))) or _
						((isnull(agstrTblData(1,apintCounter))=false or agstrTblData(1,apintCounter) <> "") and _
						(agstrTblData(2,apintCounter)>=agstrTblData(1,apintCounter))) then
					apstrMode = "済"
					agstrColor = "Khaki"
				else
					apstrMode = "未"
					agstrColor = MASTER_TABLE_FIELD
				end if
			else
				apstrMode = "未"
				agstrColor = MASTER_TABLE_FIELD
			end if


			'文字の背景色を決定
			'本部単価
			if cfSetZero(agstrTblData(7,apintCounter)) <> cfSetZero(agstrTblData(12,apintCounter)) then
				apHONBU_COLOR = MASTER_TABLE_TITLE
				apHONBU_COLOR_G = MASTER_TABLE_TITLE
			else
				apHONBU_COLOR = "Khaki"
				apHONBU_COLOR_G = agstrColor
			end if	
			'本部新単価
			if cfSetZero(agstrTblData(8,apintCounter)) <> cfSetZero(agstrTblData(13,apintCounter)) then
				apHONBU_NEW_COLOR = MASTER_TABLE_TITLE
				apHONBU_NEW_COLOR_G = MASTER_TABLE_TITLE
			else
				apHONBU_NEW_COLOR = "Khaki"
				apHONBU_NEW_COLOR_G = agstrColor
			end if	
			'店舗単価
			if cfSetZero(agstrTblData(9,apintCounter)) <> cfSetZero(agstrTblData(14,apintCounter)) then
				apTENPO_COLOR = MASTER_TABLE_TITLE
				apTENPO_COLOR_G = MASTER_TABLE_TITLE
			else
				apTENPO_COLOR = "Khaki"
				apTENPO_COLOR_G = agstrColor
			end if	
			'店舗新単価
			if cfSetZero(agstrTblData(10,apintCounter)) <> cfSetZero(agstrTblData(15,apintCounter)) then
				apTENPO_NEW_COLOR = MASTER_TABLE_TITLE
				apTENPO_NEW_COLOR_G = MASTER_TABLE_TITLE
			else
				apTENPO_NEW_COLOR = "Khaki"
				apTENPO_NEW_COLOR_G = agstrColor
			end if	
%>
		<tr>
			<!--モード-->
			<td noWrap width="35px" height="15px" bgcolor=<% = agstrColor %> ALIGN="center" Rowspan="2">
				<%= apstrMode %></td>
			<!--変更日-->
			<td noWrap width="65px" height="15px" bgcolor=<% = agstrColor %> ALIGN="left">
				<%= apstrHenko %></td>
			</td>
			<!--業者食材名-->
			<td noWrap width="250px" height="15px" bgcolor=<% = agstrColor %> ALIGN="left" colspan="2">
				<%= cfSetSpace(agstrTblData(4,apintCounter)) %></td>
			<!--業者単価開始日-->
			<td noWrap width="79px" height="15px" bgcolor=<% = agstrColor %> ALIGN="left">
				<% if agstrTblData(6,apintCounter) <> "9999/99/99" then %>
					<%= cfSetSpace(agstrTblData(6,apintCounter)) %>
				<% else %>　	<% end if %>
			</td>
			<!--業者本部単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = agstrColor %> ALIGN="right">
				<span style="background-color:<%=apHONBU_COLOR_G%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(7,apintCounter)),2,-1) %></span></td>
			<!--業者本部新単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = agstrColor %> ALIGN="right">
				<span style="background-color:<%=apHONBU_NEW_COLOR_G%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(8,apintCounter)),2,-1) %></span></td>
			<!--業者店舗単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = agstrColor %> ALIGN="right">
				<span style="background-color:<%=apTENPO_COLOR_G%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(9,apintCounter)),2,-1) %></span></td>
			<!--業者店舗新単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = agstrColor %> ALIGN="right">
				<span style="background-color:<%=apTENPO_NEW_COLOR_G%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(10,apintCounter)),2,-1) %></span></td>
		</tr>
		<tr>
			<!--更新日-->
			<td noWrap width="65px" height="15" bgcolor=<% = agstrColor %> ALIGN="left">
				<%= cfSetSpace(left(agstrTblData(2,apintCounter),10)) %></td>
			<!--業者食材コード-->
			<td noWrap width="100px" height="15px" bgcolor=<% = agstrColor %> ALIGN="right">
				<%= cfSetSpace(agstrTblData(3,apintCounter)) %>
			<!--規格-->
			<td noWrap width="150px" height="15px" bgcolor=<% = agstrColor %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(5,apintCounter)) %></td>
			<!--単価開始日-->
			<td noWrap width="70px" height="15px" bgcolor=<% = "Khaki" %> ALIGN="left">
				<% if agstrTblData(11,apintCounter) <> "9999/99/99" then %>
					<%= cfSetSpace(agstrTblData(11,apintCounter)) %>
				<% else %>　	<% end if %>
			</td>
			<!--本部単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = "Khaki" %> ALIGN="right">
				<span style="background-color:<%=apHONBU_COLOR%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(12,apintCounter)),2,-1) %></span></td>
			<!--本部新単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = "Khaki" %> ALIGN="right">
				<span style="background-color:<%=apHONBU_NEW_COLOR%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(13,apintCounter)),2,-1) %></span></td>
			<!--店舗単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = "Khaki" %> ALIGN="right">
				<span style="background-color:<%=apTENPO_COLOR%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(14,apintCounter)),2,-1) %></span></td>
			<!--店舗新単価-->
			<td noWrap width="79px" height="15px" bgcolor=<% = "Khaki" %> ALIGN="right">
				<span style="background-color:<%=apTENPO_NEW_COLOR%>;">&nbsp
				<%= FormatNumber(cfSetZero(agstrTblData(15,apintCounter)),2,-1) %></span></td>
		</tr>
<%
		next

%>
	</TABLE>

		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="hidTotalData" value=<% = aglngTotalData %>>
		<INPUT type="hidden" name="hidHyoujiKensu" value=<% = agintHyoujiKensu %>>
		<INPUT type="hidden" name="hidPhase" value=<% = agintPhase %>>
		<INPUT type="hidden" name="selKigyoList" value=<% = aglngKigyo %>>
		<INPUT type="hidden" name="hidFrom" value=<% = agstrFrom %>>
		<INPUT type="hidden" name="hidTo" value=<% = agstrTo %>>
		<INPUT type="hidden" name="hidKeusu">
		<INPUT type="hidden" name="hidKensakuHoukou">
	</FORM>
<%
end sub
%>

<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red" size="4"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

