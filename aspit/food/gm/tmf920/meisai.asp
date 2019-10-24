<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  関数名　　　　 : meisai.asp
'*  版数  　　　　 : 001
'*  機能概要  　　 : 予約日の明細画面作成|
'*  備考  　　　　 :
'*  更新履歴 　　  : 2002/07/31 Ver 001 版数を001とする       by 柴田
'************************************************************************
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

 //-->
</script>

<%
   '変数の宣言
	Dim agintPhase          'ﾌｪｰｽﾞ
	Dim aglngKigyoCd        '企業CD
    Dim agstrtotalData      'レコード件数
	Dim aglngTblData()      '検索結果格納配列
    Dim aglngGyotaiCd       '業態CD
    Dim aglngTenpoCd        '店舗CD
    Dim agstrTukihi         '年月日
    Dim apintYear           '年
    Dim apintMonth          '月
    Dim apintDay            '日
    Dim agstrResultFlg      '検索結果フラグ
	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
   if not cfSessionChk then exit sub
	
    'フィールド設定
	agintPhase = Request("hidPhase")
    aglngKigyoCd = Session("wk_ComCD")    '企業CD
    
   select case Cint(agintPhase)
   case 1
    '更新作業
     Call asKoushin

   case else
     '業態CDの取得
     aglngGyotaiCd = request("hidGyotaiCd")
	 '検索結果の表示
     Call asGetData
   end select 

  
End sub
%>


<%
sub asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの有無
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/01 Ver 001 版数を001とする  by 柴田
'************************************************************************
    
    '店舗CDの取得
   if aglngGyotaiCd = "" then
      aglngTenpoCd = Session("wk_BrcCD")
   else
      aglngTenpoCd = Request("hidTenpoCd")
   end if
    
	
	'データベース接続
	call cfConnectDatabase
	
	'データ有無チェック

	xStr ="Select M_業態.業態名称,M_店舗.店舗名称,M_ｻﾝﾒﾆｭｰ管理.予約日,M_店舗.業態CD,M_店舗.店舗CD" & _
		  ",複写履歴.複写日時,複写履歴.店舗名称,case when 複写履歴.複写元ﾒﾆｭｰ = 0 then '現メニュー' else case when 複写履歴.複写元ﾒﾆｭｰ is null then '' else '新メニュー' end end  from M_店舗" &_
		  " left join M_業態 on M_店舗.企業CD = M_業態.企業CD and M_店舗.業態CD = M_業態.業態CD" &_
		  " left join M_ｻﾝﾒﾆｭｰ管理 on M_店舗.企業CD = M_ｻﾝﾒﾆｭｰ管理.企業CD" &_
		  " and M_店舗.業態CD = M_ｻﾝﾒﾆｭｰ管理.業態CD and M_店舗.店舗CD = M_ｻﾝﾒﾆｭｰ管理.店舗CD" &_
		  " left join (select " & _
		  " M_店舗.店舗名称,M_ｻﾝ複写履歴.企業CD,M_日時.複写日時,M_日時.複写先店舗CD,M_ｻﾝ複写履歴.複写元ﾒﾆｭｰ " & _
		  " from M_ｻﾝ複写履歴 " & _
		  " inner join M_店舗 " & _
		  " on M_ｻﾝ複写履歴.企業CD = M_店舗.企業CD and M_ｻﾝ複写履歴.複写元店舗CD = M_店舗.店舗CD " & _
		  " inner join " & _ 
		  " (select 企業CD,max(複写日時) as 複写日時,複写先店舗CD from M_ｻﾝ複写履歴 group by 企業CD,複写先店舗CD) as M_日時 " & _
		  " on M_ｻﾝ複写履歴.企業CD = M_日時.企業CD " & _
		  " and M_ｻﾝ複写履歴.複写先店舗CD = M_日時.複写先店舗CD " & _
		  " and M_ｻﾝ複写履歴.複写日時 = M_日時.複写日時 " & _
		  " where M_ｻﾝ複写履歴.複写先ﾒﾆｭｰ = 1) as 複写履歴 " & _
		  " on M_店舗.企業CD = 複写履歴.企業CD and M_店舗.店舗CD = 複写履歴.複写先店舗CD " & _
		  " where M_店舗.企業CD = "& aglngKigyoCd &" and M_店舗.店舗区分 = 0"
	
   if  (aglngTenpoCd <> "NOSELECT") and aglngTenpoCd <>"" then
 	xStr = xStr & " and M_店舗.店舗CD= '"& aglngTenpoCd &"'"
   end if
   
   if (aglngGyotaiCd <> "NOSELECT") and aglngGyotaiCd <>"" then
    xStr = xStr & " and M_店舗.業態CD= '"& aglngGyotaiCd &"'"     
   end if

    xStr = xStr & " order by M_店舗.業態CD,M_店舗.店舗CD"

    agstrResultFlg = cfMkArraySearchData(xStr,agstrtotalData,aglngTblData,true)
    select case agstrResultFlg
    ' データ無し
    case SQL_DATA_NONE
     Call asDisplayMsg(1)

    ' データベースエラー
    case SQL_NG
     Call asDisplayMsg(99)
     
    ' データ有り
    case SQL_SUCCESS
     Call asMeisaiHTML
     
    end select

end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/01 Ver 001 版数を001とする  by 柴田
'************************************************************************
'変数の宣言
Dim apintIdx         'カウンタ1
Dim apintIdx2        'カウンタ2

%>
	<body>
	 <table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="840">
	  <tr valign="bottom" >
	   <td NOWRAP align="right">
		<form action="meisai.asp" method="post" name="frmchange" target="fraMeisai" onsubmit="return false">
		  <input type="hidden" name="hidPhase" value="1">
		  <input type="hidden" name="hidtotaldata" value="<% = agstrtotalData %>">
			  <% if agstrtotalData <>1 then %>
			  <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
			  bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" style="width:180px">
				 <tr>
					<td noWrap  bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="26px"><font color="white">規定予約日</font></td></tr>
				 <tr>
					<td noWrap  bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					  <input type ="text" name="hidTYear" style=" WIDTH:55px" maxlength="4">年
                        <select size="1" name="hidTMonth" style="WIDTH: 40px">
					      <option value="" >&nbsp;</option>
                        <% for apintIdx = 1 to 12 %>
                          <option value="<%= apintIdx %>"><% = apintIdx %></option>
                        <% next %>
                        </select>月
                        <select size ="1" name="hidTDay" style="WIDTH: 40px">
                          <option value="">&nbsp;</option>
                        <% for apintIdx = 1 to 31 %>
                          <option value="<%= apintIdx %>"><% =apintIdx %></option>
                        <% next %>
                        </select>日</td></tr>
                </table>
      </td></tr> 
      <tr align="center" style="height:40">
	   <td NOWRAP align="right">
                <table>
					<td nowrap>
					  <input type="button" value="設定" name="txt" style="width:90px" 
						onclick="if(afChkKakunin()){afchange();}" id="button1" name="button1"></td>
					<td nowrap>
					  <input type="reset" value="入力リセット" style="WIDTH: 90px" id="reset1" name="reset1"></td></tr>
			</table>
			   <% end if %>
	 </tr></td>	 
	<% if agstrtotalData <>1 then %>
	  <tr valign="top" >
	    <td NOWRAP align="left">
	<% else %>			
	  <tr align="center" >
	     <td NOWRAP align="center">
	<% end if %>
			  <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
				 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				 <tr>
					<td width="140px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">業態名称</font></td>
					<td width="140px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">店舗名称</font></td>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">複写日時</font></td>
					<td width="140px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">複写元店舗</font></td>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">複写元メニュー</font></td>
					<td width="180px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">予約日</font></td></tr>
				<% apintIdx = 0
                Do until apintIdx > ubound(aglngTblData,2) 
				   agstrTukihi =  aglngTblData(2,apintIdx)
				   if   agstrTukihi = "" or IsNull(agstrTukihi)=true then
				        apintYear = ""
				        apintMonth = ""
				        apintDay = ""
				   else 
				        apintYear = left(agstrTukihi,4)
				        apintMonth =mid(agstrTukihi,6,2)	
                        apintDay  = right(agstrTukihi,2)	
				   end if 
				   %>
				       <input type="hidden" name="hidapintYear" value="<%=apintYear%>">
                       <input type="hidden" name="hidapintMonth" value="<%=apintMonth%>">
                       <input type="hidden" name="hidapintDay" value="<%=apintDay%>">
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="width: 120px;height :26px">&nbsp;<%=aglngTblData(0,apintIdx) %>
						<input type="hidden" name="hidGyotaiCd" value="<%=aglngTblData(3,apintIdx)%>"></td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" style="widtn: 120px;height :26px"><%=aglngTblData(1,apintIdx) %>
						<input type="hidden" name="hidTenpoCd" value="<%=aglngTblData(4,apintIdx)%>">
						<input type="hidden" name="hidTenpoNm" value="<%=aglngTblData(1,apintIdx)%>"></td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=aglngTblData(5,apintIdx) %></td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=aglngTblData(6,apintIdx) %></td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=aglngTblData(7,apintIdx) %></td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type ="text" name="hidYear" style="WIDTH: 55px" value="<%=apintYear%>" maxlength="4">年
						<select size="1" name="hidMonth" style="WIDTH: 40px">
						<option value="" >&nbsp;</option>
                       <% for apintIdx2 = 1 to 12
                          if apintMonth <> "" then
                           if apintIdx2 = cint(apintMonth) then %>
                         <option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
                        <% else %>
                         <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
                        <% end if %>
                       <% else %>
                         <option value="<%=right("00" & apintIdx2,2)%>"><%=apintIdx2 %></option>
                       <% end if
                          next %>
                       </select>月
                       <select size ="1" name="hidDay" style="WIDTH: 40px">
                         <option value="">&nbsp;</option>
                       <% for apintIdx2 = 1 to 31
                          if apintDay <> "" then
                           if apintIdx2 = cint(apintDay) then %>
                         <option value="<%=right("00" & apintIdx2,2)%>" selected><%=apintIdx2 %></option>
                        <% else %>
                         <option value="<%=right("00" & apintIdx2,2)%>"><%= apintIdx2 %></option>
                        <% end if %>
                       <% else %>
                         <option value="<%=right("00" & apintIdx2,2)%>"><%= apintIdx2 %></option>
                       <% end if
                          next %>
                       </select>日</td></tr>
                      <% apintIdx = apintIdx + 1
                    Loop
                   %>
               </table> 
          <INPUT TYPE="hidden" name="hidSYSdate" value="<%=format(now,"yyyymmdd")%>">
		</td></tr></form></table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asKoushin()
'************************************************************************
'*  関数名　　: Sub asKoushi() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/02 Ver 001 版数を001とする  by 柴田
'************************************************************************
'変数の宣言
Dim aplngRecCunt	'レコード件数
Dim apintRecCont    '更新レコード件数
Dim apintIdx        'カウンタ
Dim apstrMonth      '月
Dim apstrDay		'日

aplngRecCunt = Request("hidtotalData")

'配列に格納
 aglngGyotaiCd = Split(Request("hidGyotaiCd"),",")
 aglngTenpoCd = Split(Request("hidTenpoCd"),",")
if aplngRecCunt = 1 then
 apintYear = Request("hidYear")
 apintMonth = Request("hidMonth")
 apintDay = Request("hidDay")
else
 apintYear = Split(Request("hidYear"),",")
 apintMonth = Split(Request("hidMonth"),",")
 apintDay =  Split(Request("hidDay"),",")
end if

aplngRecCunt = Request("hidtotalData")

'データベース接続
Call cfConnectDatabase

objConn.BeginTrans

for apintIdx = 0 to (aplngRecCunt -1)

   if aplngRecCunt <> "1" then
	if apintYear(apintIdx) <> "" and  apintYear(apintIdx) <> " "then
	  apstrMonth = right("00" & Cint(apintMonth(apintIdx)),2)
	  apstrDay = right("00" & Cint(apintDay(apintIdx)),2)
	  agstrTukihi =Cint(apintYear(apintIdx))& "/" &apstrMonth& "/" &apstrDay
	else
	  agstrTukihi=""
	end if
   else 
    if apintYear <>""then
      apstrMonth = right("00" & Cint(apintMonth),2)
	  apstrDay = right("00" & Cint(apintDay),2)
	  agstrTukihi =Cint(apintYear)& "/" &apstrMonth& "/" &apstrDay
	else
	  agstrTukihi=""
	end if
   end if

	xStr ="Select 企業CD,業態CD,店舗CD,予約日,ﾕｰｻﾞID,更新日付 from M_ｻﾝﾒﾆｭｰ管理 where 企業CD = " & aglngKigyoCd &" and 店舗CD = "& Cint(aglngTenpoCd(apintIdx))
	agstrResultFlg = cfMkArraySearchData(xStr,agstrTotalData,aglngTblData,false)

	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ登録
		if agstrTukihi<>"" then
			xStr = "INSERT INTO M_ｻﾝﾒﾆｭｰ管理 ("
			xStr = xStr & "企業CD,業態CD,店舗CD,予約日,ﾕｰｻﾞID,更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & aglngKigyoCd & ","
			xStr = xStr & Cint(aglngGyotaiCd(apintIdx)) & ","
			xStr = xStr & Cint(aglngTenpoCd(apintIdx)) & ","
			xStr = xStr & "'" & agstrTukihi & "',"
			xStr = xStr & "'" & Session("LogonID") & "',"
			xStr = xStr & "'" & cfSetDateTime() & "')"
			objConn.EXECUTE xStr,apintRecCont
	    end if
	    
	case SQL_SUCCESS
	'データ更新 
		if agstrTukihi<>"" then	
			xStr = "UPDATE M_ｻﾝﾒﾆｭｰ管理 SET "
			xStr = xStr & "予約日 = '" & agstrTukihi & "',"
			xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
			xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
			xStr = xStr & " where 企業CD = " & aglngKigyoCd &" and 店舗CD = "& Cint(aglngTenpoCd(apintIdx)) &" and 業態CD= "& Cint(aglngGyotaiCd(apintIdx))
		else
			xStr = "DELETE FROM M_ｻﾝﾒﾆｭｰ管理 "
			xStr = xStr & " where 企業CD = " & aglngKigyoCd &" and 店舗CD = "& Cint(aglngTenpoCd(apintIdx)) &" and 業態CD= "& Cint(aglngGyotaiCd(apintIdx))
		end if
		objConn.EXECUTE xStr,apintRecCont

   case SQL_NG
   'データベースエラー
        objConn.RollbackTrans
        CallasDisplayMsg(99)
        exit sub
   end select
    
Next
		
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
            objConn.RollbackTrans
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,true)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase

 end sub %>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/31 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
	    apstrMsg = "検索データがありません"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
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

<% sub csFuncChkLength()
'************************************************************************
'*  関数名　　: sub csFuncChkLength()
'*  版数　　　: 001
'*  機能概要　: 文字数をカウント。4桁以外でエラーメッセージ
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/08/05 Ver 001 版数を001とする  by 柴田
'************************************************************************
%>
function csFuncChkLength(txtBox)
{
	var xValue=txtBox.value;
	
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
	  xValue=xValue.replace(" ", "").replace("　", "");
	}
	
	if (xValue==''){
	      return true};
	
	if (xValue.length !== 4){
		alert("年は西暦4桁で入力してください");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncChkSpaceDate()
'************************************************************************
'*  関数名　　: sub csFuncChkSpaceDate()
'*  版数　　　: 001
'*  機能概要　: 日付の空文字＆妥当チェック
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************
%>
function csFuncChkSpaceDate(xYear,xMonth,xDay)
{

	var xYear=xYear.value;
	var xMonth=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	<%'年の半角全角スペースを削除%>
	while(xYear.search("[ 　]")!=-1){
        xYear=xYear.replace(" ", "").replace("　", "");
	}
	<%'月の半角全角スペースを削除%>
	while(xMonth.search("[ 　]")!=-1){
		xMonth=xMonth.replace(" ", "").replace("　", "");
	}
	<%'日の半角全角スペースを削除%>
	while(xDay.search("[ 　]")!=-1){
		xDay=xDay.replace(" ", "").replace("　", "");
	}
	
	if (xYear=='' && xMonth=='' && xDay==''){
	      return true};
	else{
	   if (xYear!=='' && xMonth!=='' && xDay!==''){
	      return true;}
	   else{
		alert("日付の設定が誤っています");
		}
		return false;
	} 
}

<% end sub %>

<% sub csFuncChkDate()
'************************************************************************
'*  関数名　　: sub csFuncChkDate()
'*  版数　　　: 001
'*  機能概要　: 日付の妥当チェック
'*  引数　　　: xYear 年(yyyy), xMonth 月(m), xDay 日(d), 
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************
%>
function csFuncChkDate(xYear,xMonth,xDay)
{
	var xYear=xYear.value;
	var xMonth=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	<%'年の半角全角スペースを削除%>
	while(xYear.search("[ 　]")!=-1){
        xYear=xYear.replace(" ", "").replace("　", "");
	}
	<%'月の半角全角スペースを削除%>
	while(xMonth.search("[ 　]")!=-1){
		xMonth=xMonth.replace(" ", "").replace("　", "");
	}
	<%'日の半角全角スペースを削除%>
	while(xDay.search("[ 　]")!=-1){
		xDay=xDay.replace(" ", "").replace("　", "");
	}
	
	if (xYear=='' && xMonth=='' && xDay==''){
		return true;
	}

	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		if(xYear.disabled == false){
			xYear.focus();
		}
		return false;
	}
	return true;
}
<% end sub %>

<% sub csFuncDatecompare1()
'*************************************************************************************
'*  関数名　　: sub csFuncDatecompare()
'*  版数　　　: 001
'*  機能概要　: 日付比較
'*  引数　　　: xFromYear 年(From), xFromMonth 月(From), xFromDay 日(From)
'*      　　　: xToYear 年(To), xToMonth 月(To), xToDay 日(To)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*************************************************************************************
%>
function csFuncDatecompare1(xFromYear,xFromMonth,xFromDay,xToYear,xToMonth,xToDay,sDate)
{
	var FromYear=xFromYear.value;
	var FromMonth=xFromMonth.value;
	var FromDay=xFromDay.value;
	var FromDate;
	var ToYear=xToYear.value;
	var ToMonth=xToMonth.value;
	var ToDay=xToDay.value;
	var ToDate;
	var chkstr;
	var i;
	var sDate = <% = format(now,"yyyymmdd") %>
	
	FromDate = FromYear;
	//From月のフォーマット
	if (FromMonth.length == 1){
		FromDate = FromDate + "0" + FromMonth;
	}else{
		FromDate = "" + FromDate + FromMonth;
	}
	//From日のフォーマット
	if (FromDay.length == 1){
		FromDate = FromDate + "0" + FromDay;
	}else{
		FromDate = "" + FromDate + FromDay;
	}
	ToDate = ToYear;
	//To月のフォーマット
	if (ToMonth.length == 1){
		ToDate = ToDate + "0" + ToMonth;
	}else{
		ToDate = "" + ToDate + ToMonth;
	}
	//To日のフォーマット
	if (ToDay.length == 1){
		ToDate = ToDate + "0" + ToDay;
	}else{
		ToDate = "" + ToDate + ToDay;
	}
	
	if((ToDate =='')==true)
	{return true;}
	
	if((FromDate=='')==true)
	  {if(eval(ToDate) < eval(sDate))
	  {return false;}
     return true;}

	if (eval(FromDate) > eval(ToDate)){
		return false;}
	return true;
}


<% end sub %>

<script Language="JavaScript">
<!--
function afchange()
{
var kazu = <%= agstrtotalData %>
for (i = 0 ; i<=(kazu - 1); i++)
{
document.frmchange.hidYear[i].value = document.frmchange.hidTYear.value;
document.frmchange.hidMonth[i][document.frmchange.hidTMonth.selectedIndex].selected = true;
document.frmchange.hidDay[i][document.frmchange.hidTDay.selectedIndex].selected = true;
}
}

function afChkKakunin()
{
//予約日チェック(ALLスペース、全部入力以外は不可)
if( csFuncChkSpaceDate(document.frmchange.hidTYear,document.frmchange.hidTMonth,document.frmchange.hidTDay)==false)
{return false};
//年の数値チェック
if(csFuncIsNumeric(document.frmchange.hidTYear)==false)
{return false};
//年の桁チェック(4桁以外は不可)
if (csFuncChkLength(document.frmchange.hidTYear)==false)
{return false};
//半角・全角チェック
csFuncToHankaku(document.frmchange.hidTYear);
//予約日の妥当性チェック
if(csFuncChkDate(document.frmchange.hidTYear,document.frmchange.hidTMonth,document.frmchange.hidTDay)==false)
{return false};
return true;
}


function afKoushinChkHandan()
{
var kazu2 = <%= agstrtotalData %>
if((kazu2 == 1)==true)
//更新・登録レコード件数が1件のとき
  {if((afKoushinChk1())==false)
  {return false;}
}else
//更新・登録レコード件数が複数のとき
  {if((afkoushinChkF())==false)
  {return false;}
 return true;
 }

function afKoushinChk1()
{
//予約日チェック(ALLスペース、全部入力以外は不可)
if(csFuncChkSpaceDate(document.frmchange.hidYear,document.frmchange.hidMonth,document.frmchange.hidDay)==false)
{ return false};
//年の数値チェック
if(csFuncIsNumeric(document.frmchange.hidYear)==false)
{return false};
//半角・全角チェック
if(csFuncToHankaku(document.frmchange.hidYear)==false)
{return false};
//年の桁数チェック(4桁以外は不可)
if (csFuncChkLength(document.frmchange.hidYear)==false)
{return false};
//予約日の妥当性チェック
if(csFuncChkDate(document.frmchange.hidYear,document.frmchange.hidMonth,document.frmchange.hidDay)==false)
{return false};
//システム日付をまたぐ変更は警告
if(cfCheckSysOver(document.frmchange.hidapintYear,document.frmchange.hidapintMonth,document.frmchange.hidapintDay,document.frmchange.hidYear,document.frmchange.hidMonth,document.frmchange.hidDay)==false)
{if(confirm("現行メニューが変更されますがよろしいですか？")==false)
{return false;}
}
return true;
}


function afkoushinChkF()
{
var kazu2 = <%= agstrtotalData %>
var xTenpoNm = ""
for (y = 0 ; y<=(kazu2 - 1); y++)
{
var stenpoNm=document.frmchange.hidTenpoNm[y].value
//予約日チェック(ALLスペース、全部入力以外は不可)
if(csFuncChkSpaceDate(document.frmchange.hidYear[y],document.frmchange.hidMonth[y],document.frmchange.hidDay[y])==false)
{ return false};
//年の数値チェック
if(csFuncIsNumeric(document.frmchange.hidYear[y])==false)
{return false};
//半角・全角チェック
if(csFuncToHankaku(document.frmchange.hidYear[y])==false)
{return false};
//年の桁数チェック(4桁以外は不可)
if (csFuncChkLength(document.frmchange.hidYear[y])==false)
{return false};
//予約日の妥当性チェック
if(csFuncChkDate(document.frmchange.hidYear[y],document.frmchange.hidMonth[y],document.frmchange.hidDay[y])==false)
{return false};
//システム日付をまたぐ変更は警告
if(cfCheckSysOver(document.frmchange.hidapintYear[y],document.frmchange.hidapintMonth[y],document.frmchange.hidapintDay[y],document.frmchange.hidYear[y],document.frmchange.hidMonth[y],document.frmchange.hidDay[y])==false)
{if(xTenpoNm =="")
{xTenpoNm=stenpoNm;}
else
{xTenpoNm=xTenpoNm + "," + " " + stenpoNm;}
}
}
if(xTenpoNm!=="")
{if(confirm(xTenpoNm + "の現行メニューが変更されますが、よろしいですか？")==false)
{return false};
}
}
return true;
}

function cfCheckSysOver(xFromYear,xFromMonth,xFromDay,xToYear,xToMonth,xToDay,sDate)
//処理概要 :	システム日付をまたぐ変更のチェック
//更新日付 :	2002/08/30 Rev 1.0.0 新規作成　by みやぎ
{
	var FromYear=xFromYear.value;
	var FromMonth=xFromMonth.value;
	var FromDay=xFromDay.value;
	var FromDate;
	var ToYear=xToYear.value;
	var ToMonth=xToMonth.value;
	var ToDay=xToDay.value;
	var ToDate;
	var SysDate=document.frmchange.hidSYSdate.value;
	
	FromDate = FromYear;
	//From月のフォーマット
	if (FromMonth.length == 1){
		FromDate = FromDate + "0" + FromMonth;
	}else{
		FromDate = "" + FromDate + FromMonth;
	}
	//From日のフォーマット
	if (FromDay.length == 1){
		FromDate = FromDate + "0" + FromDay;
	}else{
		FromDate = "" + FromDate + FromDay;
	}
	ToDate = ToYear;
	//To月のフォーマット
	if (ToMonth.length == 1){
		ToDate = ToDate + "0" + ToMonth;
	}else{
		ToDate = "" + ToDate + ToMonth;
	}
	//To日のフォーマット
	if (ToDay.length == 1){
		ToDate = ToDate + "0" + ToDay;
	}else{
		ToDate = "" + ToDate + ToDay;
	}
	
	if((ToDate =='')==true)
	{ToDate ='99999999'}
	if((FromDate =='')==true)
	{FromDate ='99999999'}
	
	if(eval(FromDate)<=eval(SysDate)&&eval(SysDate)<eval(ToDate)){return false};
	if(eval(FromDate)>eval(SysDate)&&eval(SysDate)>=eval(ToDate)){return false};
	return true;
}
//-->
<% Call csFuncChkDate
   Call csFuncToHankaku
   Call csFuncIsNumeric
   Call csFuncChkLength
   Call csFuncChkSpaceDate
   Call csFuncDatecompare1    %>
</script>