<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 顧客一覧の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　	 :  2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	<% call csFuncIsBlank %>
	<% call csFuncToHankaku %>
	<% call csFuncIsNumeric2 %>


function afPluschk(xObject)
/* マイナス入力チェック*/
//メッセージ表示・セットフォーカス
{
var xVal = xObject.value;
if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
}
-->
</script>
<%		
Dim agintError			'エラーコード
Dim aglngKigyoCD		'企業CD
Dim agstrTEL			'電話番号
Dim agstrNAME			'氏名
Dim agstrSyaNAME		'会社名
Dim agintKbn			'法人・個人区分
Dim agintKokyakuCD		'顧客Cd
Dim agstrSQL			'SQL
Dim agarrMeisai()		'検索結果格納配列
Dim agTemp				
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'作成日時
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintKensakuHoko	'検索方向
Dim agintPhase			'フェイズ
Dim agintHyojiKensu		'表示件数
Dim agintResultFlg		'検索結果
Dim agintTenpoCD		'店舗CD
Dim agintSaishinY
Dim agintSaishinM
Dim agintSaishinD
Dim agstrSaishin
Dim agintRaiten

	call asMain
	
Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apintidx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Request("hidKigyoCD")
	agstrTEL = Request("txtDenwa")
	agstrNAME = Request("txtShimei")
	agstrSyaNAME = Request("txtKaisya")
	agintKbn = Request("selHKKbn")
	agintKokyakuCD = Request("txtKokyakuCD")
	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	agintKensakuHoko = Request("hidKensakuHoukou")					'検索方向
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 1:改ページ)
	agintRcdNum		= cint(Request("hidRcdNumber"))					'検索開始位置
	agintHyojiKensu = request("selKensu")							'表示件数
	agintTenpoCD = request("selTenpo")
	
	'最新来店日情報
	agintSaishinY = request("selSaishinYear")
	agintSaishinM = request("selSaishinMonth")
	agintSaishinD = request("selSaishinDay")
	agstrSaishin = cstr(right("0000" & agintSaishinY,4)) & "/" & cstr(right("00" & agintSaishinM,2)) & "/" & cstr(right("00" & agintSaishinD,2))
	agintRaiten = request("selDaisyo")
	
	agintError = 0
	for apintidx = 0 to 3
		select case apintidx
		case 0
			if agintPhase = 0 then call afSerchData()
		case 1
			if agintPhase = 0 then call afSetData()
		case 2
			call afGetData()
		case 3
			call asSetHTML
		end select	
		if agintError <> 0 then
			call asErrorHTML
			exit sub
		end if
	next
	
end sub

function afSerchData
'************************************************************
'ファイル名	 ：sub afSetData
'版数		 ：001
'機能概要	 ：検索処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
	
	afSerchData = false
	
	agstrSessionID = session.SessionID
	agstrSysDate = cfSetdatetime()				'作成日付
	
	agstrSQL = "select '" & agstrSessionID & "' as SESSIONID,'" & agstrSysDate &"' as 作成日時,"
	agstrSQL = agstrSQL & "I_顧客.企業CD,I_顧客.顧客CD,電話番号,氏名,ｶﾅ氏名,会社名,住所 from I_顧客 "
	agstrSQL = agstrSQL & "left join I_顧客実績 on I_顧客.企業Cd = I_顧客実績.企業CD and I_顧客.顧客Cd = I_顧客実績.顧客CD "
	agstrSQL = agstrSQL & "where I_顧客.企業CD = " & aglngKigyoCD
	if agstrTEL <> "" then 
		agstrSQL = agstrSQL & " AND 電話番号 = '" & agstrTEL & "'"
	end if
	if agstrNAME <> "" then
		agstrSQL = agstrSQL & " AND (氏名 LIKE '%" & agstrNAME & "%' or ｶﾅ氏名 LIKE '%" & agstrNAME & "%')"
	end if
	if agstrSyaNAME <> "" then
		agstrSQL = agstrSQL & " AND (会社名 LIKE '%" & agstrSyaNAME & "%' or ｶﾅ会社名 LIKE '%" & agstrSyaNAME & "%')"
	end if
	if agintKbn <> "9" then
		agstrSQL = agstrSQL & " AND 法人個人区分 = " & agintKbn
	end if
	if agintKokyakuCD <> "" then
		agstrSQL = agstrSQL & " AND I_顧客.顧客CD = " & agintKokyakuCD
	end if
	if agintTenpoCD <> "NOSELECT" then
		agstrSQL = agstrSQL & " AND I_顧客.店舗CD = " & agintTenpoCD
	end if
	if IsDate(agstrSaishin) = true then
		if agintRaiten = 0 then
			agstrSQl = agstrSQL & " AND I_顧客実績.来店日 < '" & agstrSaishin & "'"
		else
			agstrSQl = agstrSQL & " AND I_顧客実績.来店日 >= '" & agstrSaishin & "'"
		end if
	end if
	agstrSQl = agstrSQL & " group by I_顧客.企業CD,I_顧客.顧客CD,電話番号,氏名,ｶﾅ氏名,会社名,住所"
	
	select case cfMkArraySearchData(agstrSQL,agTemp,agarrMeisai,True)	
	case SQL_NG
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE	
		agintError = SQL_DATA_NONE
		exit Function
	end select
	
	afSerchData = true
	
end function

function afSetData
'************************************************************
'ファイル名	 ：sub afSetData
'版数		 ：001
'機能概要	 ：ワークテーブルに格納処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apstrSQL 

	afSetData = false
		
	IF cfConnectDatabase = FALSE then
		agintError = SQL_NG
		EXIT FUNCTION
	END IF
	
	apstrSQL = "insert into WI_顧客一覧 "
	apstrSQL = apstrSQL & "(SESSIONID,作成日時,"
	apstrSQL = apstrSQL & "企業CD,顧客CD,"
	apstrSQL = apstrSQL & "電話番号,氏名,"
	apstrSQL = apstrSQL & "ｶﾅ氏名,会社名,"
	apstrSQL = apstrSQL & "住所) "
	agstrSQL = apstrSQL & agstrSQL
	
	select case cfExecSql(agstrSQL)
	case FALSE
		call cfCloseDatabase 
		agintError = SQL_NG
		exit function
	case true	
		call cfCloseDatabase 
	end select
		
	afSetData = true

end function

function afGetData
'************************************************************
'*ファイル名		：sub afGetData
'*版数			：001
'*機能概要		：ワークテーブルからデータ取得
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************

	afGetData = false
	agstrsql = " SELECT 電話番号,氏名,ｶﾅ氏名,会社名,住所,顧客CD FROM WI_顧客一覧 WHERE SESSIONID = '" & agstrSessionID & "' and 作成日時= '" & agstrSysDate &"' " & _
			   " ORDER BY 顧客CD asc"
	
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agarrMeisai,true)
	select case agintResultFlg
	case SQL_DATA_NONE			'データ無し処理
		agintError = SQL_DATA_NONE
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		agintError = SQL_DATA_DEL
		exit function
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select

	afGetData = true
	
end function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintidx
Dim i
%>
	<body>
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<center>
	<table   height=100%  width="790px">
	<tr height=70px><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1; overflow: no; ALIGN: center; top: 5px;">
		<!--ページ検索部-->
<% 
	select case agintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
				<TR><TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				<TD width=50%>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
									
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
					</TABLE>	
				</TD>
				<TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				</TR>
			</TABLE>			
<%
	'最後のページのときの処理
	case BUTTON_BACK
%>		
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
				<TR>
				<TD  width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD>
				<TD width=25% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				</TR>
			</TABLE>			

<%		
	'途中のページのときの処理
	case BUTTON_BOTH
%>	
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
				<TR><TD width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
				  		onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD></TR>
			</TABLE>			

<%	 
	'最初のページのときの処理
	case BUTTON_NEXT
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
				<TR><TD width=25% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>			
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD><TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD>
				</TR>
			</TABLE>			
<%	
	end select
%>	
	<table WIDTH="760px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="10%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">顧客コード</font></td>
			<td width="14%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">氏名</font></td>
			<td width="14%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">カナ氏名</font></td>
			<td width="15%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">会社名</font></td>
			<td width="34%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">住所</font></td>
			<td width="13%"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">電話番号</font></td>
		</tr>
	</table>
	</div></td></tr>
	<tr><td>
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; ALIGN: center; top: 53px;">
	<!--明細部-->
	<table WIDTH="760px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<%for apintidx = 0 to ubound(agarrMeisai,2) %>
		<tr>
			<td width="10%"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><A HREF="javascript:parent.fraTitle.asOpenWin(<%=agarrMeisai(5,apintidx)%>,1)" target="_parent"><%=agarrMeisai(5,apintidx)%></A></font></td>
			<td width="14%"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(1,apintidx))%></font></td>
			<td width="14%"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(2,apintidx))%></font></td>
			<td width="15%"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(3,apintidx))%></font></td>
			<td width="34%"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(4,apintidx))%></font></td>
			<td width="13%"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(0,apintidx))%></font></td>
		</tr>
	<%next%>
	</table>
	</div></td></tr></table></center>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidPhase" value="1">
	<INPUT type="hidden" name="hidKensakuHoukou" value="<% = agintKensakuHoko%>">
	<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum%>">
	<INPUT type="hidden" name="selKensu" value="<% = agintHyojiKensu%>">
	<INPUT type="hidden" name="hidSysDate" value="<% = agstrSysDate%>">
	<INPUT type="hidden" name="hidSessionID" value="<% = agstrSessionID%>">
	</form>
	</body>
	<script language="javascript">
	<!--
		function MovePage(xNum)
		{
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.hidPhase.value=1;		
			frmMeisai.hidRcdNumber.value=<%=agintHyojiKensu%> * (xNum - 2);
			frmMeisai.submit();
		}
	
	-->
	</script>
	</html>
<%
end sub

sub asErrorHTML()
'***********************************************
'*ファイル名   ：sub asErrorHTML
'*版数　　　　　:001
'*機能概要　　　:エラーメッセージ
'*戻り値　　　　:無し
'*備考　　　　　:
'*更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'***********************************************
dim apstrMsg

	select case agintError
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "他のユーザによってデータが削除されました"
	case SQL_DATA_NONE
		apstrMsg = "対象データが存在しません"
	end select
	%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</body>
	</html>
<%end sub%>