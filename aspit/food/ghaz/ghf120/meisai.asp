<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	
	Dim aglngKigyoCd				'企業CD
	Dim aglngTenpoCd				'店舗CD
	Dim Fdate						'from日付
	Dim Tdate						'to日付
	Dim HYOUJI_KENSU	 			'表示件数
	Dim Kensakuhoukou
	Dim apintPhase
	Dim apintIdx
	Dim meisaiKensu					'明細件数
	Dim denpyouKensu				'伝票件数
	Dim apintHandan					'比較用店舗CD
	Dim apintYMD					'比較用発注締時間
	Dim apstrTenpoNm				'店舗名称

	 	
	
	'メイン
	call Main
	
sub Main()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/05 Ver 001 by 柴田
'************************************************************************
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = request("hidKigyoCd")
	aglngTenpoCd = request("selTenpoList")
	HYOUJI_KENSU = request("selHyoujiKensuList")
	apintPhase = request("hidJokenFlg")
	Kensakuhoukou = request("hidKensakuhoukou")
	Fdate = request("hidFdate")
	aglngRcdNum = clng(Request("hidRcdNumber"))
	
	
   if Fdate = "" then
	Fdate = request("Fyear") & "/" & request("Fmonth") & "/" & request("Fday")
   end if
	
	
  select case apintPhase
  case "1"
	Tdate = request("hidTdate")
   if Tdate = "" then
	Tdate = request("Tyear") & "/" & request("Tmonth") & "/" & request("Tday")
   end if

    xStr = "select D_発注締め.店舗CD,M_店舗.店舗名称,D_発注締め.発注締年月日,Sum(D_発注締め.伝票枚数),Sum(D_発注締め.発注行数) "&_
           "from D_発注締め inner join M_店舗 " &_
           "on D_発注締め.企業CD = M_店舗.企業CD and D_発注締め.店舗CD = M_店舗.店舗CD " &_
           "where D_発注締め.企業CD =" & aglngKigyoCd & " and D_発注締め.発注締年月日 >= '" & Fdate &"' and  D_発注締め.発注締年月日 <= '"& Tdate & "'"
           
    if aglngTenpoCd <>"NOSELECT" then
    xStr = xStr & " and D_発注締め.店舗CD = '"& aglngTenpoCd &"'"     
    end if
    
    xStr = xStr & "group by D_発注締め.店舗CD,M_店舗.店舗名称,D_発注締め.発注締年月日"
    xStr = xStr & " order by D_発注締め.発注締年月日,D_発注締め.店舗CD"
    
  agblnResultFlg = cfMkSearchTbl(xStr,Kensakuhoukou,HYOUJI_KENSU,aglngRcdNum,aglngTotalData,agstrTblData,true)
    
  case "2"
    xStr = " select M_店舗.店舗CD,M_店舗.店舗名称, "&_
           "case when  D_発注締め.企業CD is null then '9999/99/99'else D_発注締め.発注締年月日 end, "&_
           "case when  D_発注締め.企業CD is null then '0' else  sum(D_発注締め.伝票枚数) end, "&_
           "case when  D_発注締め.企業CD is null then '0' else sum(D_発注締め.発注行数) end "&_
           "from M_店舗 left join "&_
           "(select * from D_発注締め where '" & Fdate &"' = D_発注締め.発注締年月日) as D_発注締め "&_
           "on D_発注締め.企業CD = M_店舗.企業CD and D_発注締め.店舗CD = M_店舗.店舗CD "&_
           "where M_店舗.企業CD = " & aglngKigyoCd & " "&_
           "group by M_店舗.店舗CD,M_店舗.店舗名称,D_発注締め.発注締年月日,D_発注締め.企業CD "&_
           "order by M_店舗.店舗CD,D_発注締め.発注締年月日,D_発注締め.企業CD"

 '   xStr = "select D_発注締め.店舗CD,M_店舗.店舗名称,D_発注締め.発注締年月日,Sum(D_発注締め.伝票枚数),Sum(D_発注締め.発注行数) "&_
 '          "from D_発注締め inner join M_店舗 " &_
 '          "on D_発注締め.企業CD = M_店舗.企業CD and D_発注締め.店舗CD = M_店舗.店舗CD " &_
 '          "where D_発注締め.企業CD = " & aglngKigyoCd & " and '" & Fdate & "' = D_発注締め.発注締年月日 " &_
 '          "group by D_発注締め.店舗CD,M_店舗.店舗名称,D_発注締め.発注締年月日 "&_
 '          "order by D_発注締め.店舗CD,D_発注締め.発注締年月日"
           
  agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,true)
  end select
   

  select case agblnResultFlg
  case SQL_DATA_NONE
    Call asDisplayMsg(1)
    exit sub
  case SQL_DATA_DEL
    Call asDisplayMsg(2)
    exit sub
  case SQL_NG
    Call asDisplayMsg(99)
    
  case else 
    if apintPhase= "2" then 
     agblnResultFlg = BUTTON_NONE
    end if
  
    Call asMeisaiHTML
    
  end select
    
end sub

%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/05 Ver 001 版数を001とする  by 柴田
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim i
%>
		
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>	
	
	<% 
	  	
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();'>"
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();'>"
		apblnBackBtn = ""
	end select
	
	%>
	<body>
	<table width=100% height="<%=(ubound(agstrTblData,2) + 1) * 22 + ubound(agstrTblData,2) + 1 + 82%>px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
	<td  align="center">
	<table WIDTH="500px" ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<tr>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnBackBtn%></td>
            <%  if apintPhase= "1" then %>
			<td width=50% align=center>
			 <table WIDTH=280px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
			   <tr>
				<td width=100% height=26px align=center bgcolor=<% = ORDER_TABLE_TITLE %>>
				<font color=white>件数：</font>
				<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
				<font color=white>件(</font>
				<% if ccur(aglngTotalData) <= ccur(HYOUJI_KENSU) then%>
					<font color=white>1</font>
				<%else%>
				<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for i=1 to ccur((aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU)
					if i = clng(aglngRcdNum)/clng(HYOUJI_KENSU)+1 then
						%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
					else
						%><OPTION value="<%=i%>"><%=i%></OPTION><%
					end if
				next%></SELECT>
				<%end if%>
				<font color=white>/ <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
			<% end if %>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnNextBtn%></td>
	</tr></table>
	<%	
		'結果表示
		   call asSyousaiHTML
	%>
 </td></tr></table>
 </body>
 </html><%
end sub
%>

<%
Sub asSyousaiHTML()
'************************************************************************
'*  関数名　　: Sub asSyousaiHTML()
 
'*  版数　　　: 001
'*  機能概要　: 日別検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 柴田
'************************************************************************   

 %>
	<table WIDTH="530px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %> " bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height=22px>
		    <TD align="center" bgColor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="15%"><FONT color="white">店舗コード</FONT></TD>
		    <TD align="center" bgColor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="38%"><FONT color="white">店舗名称</FONT></TD>
		<% if apintPhase= "1" then %>
		    <TD align="center" bgColor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="20%"><FONT color="white">発注日</FONT></TD>
		<% end if %>
			<TD align="center" bgColor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="15%"><FONT color="white">伝票件数</FONT></TD>
			<TD align="center" bgColor="<% = ORDER_TABLE_TITLE %>" NOWRAP width="15%"><font color="white">明細件数</FONT></TD></TR>
			
	    <%  
	     for apintIdx = 0 to ubound(agstrTblData,2) %>
		<tr height=22px>
		    <TD align="right" bgColor="<% = ORDER_TABLE_FIELD %>" NOWRAP width="15%"><% =agstrTblData(0,apintIdx) %></TD>
		    <TD align="left" bgColor="<% = ORDER_TABLE_FIELD %>" NOWRAP width="38%"><% =agstrTblData(1,apintIdx) %></TD>
		<% if apintPhase= "1" then %>
		    <TD align="center" bgColor="<% = ORDER_TABLE_FIELD %>" NOWRAP width="20%"><% =agstrTblData(2,apintIdx) %></TD>
		<% end if %>
			<TD align="right" bgColor="<% = ORDER_TABLE_FIELD %>" NOWRAP width="15%"><% =agstrTblData(3,apintIdx) %></TD>
			<TD align="right" bgColor="<% = ORDER_TABLE_FIELD %>" NOWRAP width="15%"><% =agstrTblData(4,apintIdx) %></TD></TR>
	<%     next 

%>
</table>
 	<form  name="frmChgPage" action="meisai.asp" method="POST" target="fraMeisai">
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
				<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
				<input type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
				<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
				<input type="hidden" name="selHyoujiKensuList" value="<% = HYOUJI_KENSU %>">
				<input type="hidden" name="hidJokenFlg" value="<% = apintPhase %>">
				<input type="hidden" name="hidFdate" value="<% = Fdate %>">
				<input type="hidden" name="hidTdate" value="<% = Tdate %>">
</form>
<%
end Sub
%>
	        


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/05 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
	    apstrMsg = "検索データがありません"
	case 2
	    apstrMsg = "他のユーザーによりデータが消去されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
    case 100
        apstrMsg = "SQL成功。検索データ有り"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
	</head>
	
	<body onload="frmCommand.submit();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		<form action="command.asp" method="POST" name="frmCommand" target="fraCommand">
		<input type="hidden" name="hidCommandPhase" value="0"></form>		
		</table>
	</body>
	</html>
	<%
End sub
%>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


function MovePage(xNum)
{
	<% if apintPhase= "1" then %>
	frmChgPage.hidKensakuHoukou.value=1
	frmChgPage.hidRcdNumber.value=<% = HYOUJI_KENSU%> * (xNum - 2);
	frmChgPage.submit();
	<% end if %>
}
//-->
</script>
