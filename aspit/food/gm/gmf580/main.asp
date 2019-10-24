<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : Main.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データの登録・削除・検索
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%  dim i
	dim j
	dim gmPhase   '処理
	dim gmyear	  '検索用年度
	
	call asMain

sub asMain
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<script language="javascript">
	<!---
	//ブラウザの戻るボタンを無効化
		history.forward();
	function copyHTML(){
	var makeHTML
		
		makeHTML = "<table width=120 BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>"
		makeHTML = makeHTML +" <tr>"
		makeHTML = makeHTML +"   <td bgcolor=<% = MASTER_TABLE_TITLE %> width=100px height=10px nowrap>" 
		makeHTML = makeHTML +"     <font color=white>複写元</font></td>"
		makeHTML = makeHTML +"   <td width=137px bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>"
		makeHTML = makeHTML +"     <font size=2><%=request("nendo")%>年</font>"
		makeHTML = makeHTML +"   </td>"
		makeHTML = makeHTML +"   <td bgcolor=<% = MASTER_TABLE_TITLE %> width=100px height=10px nowrap>" 
		makeHTML = makeHTML +"     <font color=white>複写先</font></td>"
		makeHTML = makeHTML +"   <td width=130px bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>"
		makeHTML = makeHTML +"     <select id=2 name=copySaki style=WIDTH:70px>"
		makeHTML = makeHTML +"		 <option value=<%= year(now) -1%>><%= year(now) - 1%></option>"
		makeHTML = makeHTML +"		 <option selected value=<%= year(now)%>><%= year(now)%></option>" 
		makeHTML = makeHTML +"		 <option value=<%= year(now) + 1%>><%= year(now) + 1%></option>" 
		makeHTML = makeHTML +"		 <option value=<%= year(now) + 2%>><%= year(now) + 2%></option>" 
		makeHTML = makeHTML +"		 <option value=<%= year(now) + 3%>><%= year(now) + 3%></option>" 
		makeHTML = makeHTML +"	   </select>年</td>"
		makeHTML = makeHTML +"  </tr>"
		makeHTML = makeHTML +"</table>"
		makeHTML = makeHTML +"<table align=center>"
		makeHTML = makeHTML +"  <tr><td>"
		makeHTML = makeHTML +"      <input type=button value=登録 onclick=javascript:parent.main.selectind();javascript:if(parent.header3.afChk()){parent.main.frmHoliday.submit();} style=height:25px;width:100px id=backB name=backB></td>"
		makeHTML = makeHTML +"    <td>"
		makeHTML = makeHTML +"      <input type=button value=戻る onclick=com.submit();javascript:parent.main.back(); style=height:25px;width:100px id=goB name=goB></td>"
		makeHTML = makeHTML +"  </tr></table>"
		
		divCopy.innerHTML = makeHTML
		divSent.innerHTML = "<table height=0></table>"
	}
	function back(){
		var makeHTML
		
		makeHTML = "<input type=button value=複写登録 style=height:25px;width:100px onclick=com2.submit();javascript:copyHTML(); id=button1 name=button1>"
		
		divSent.innerHTML = makeHTML					
		divCopy.innerHTML = "<table height=0></table>"
	}
	function selectind(){
	var indx;
		indx = parent.main.frmHoliday.copySaki.selectedIndex;
		parent.main.frmHoliday.selectedT.value = indx;
	}
	/*function listind(ind){
		parent.header2.frmNendo.nendo.options(ind).selected = true;
		com.action="main.asp"
		com.target="main"
		com.submit();
	}
	function newdate(){
		//alert("該当年のデータは存在しません。")
	}*/
	//--->
	</script>
	</head>
	<%	
	
	
	'フェイズ
	gmPhase = request("hidphase")
		
	if gmPhase ="" or isnull(gmPhase) then
		exit sub
	else
	
	select case gmPhase 
	case 0  '検索押下時
		call KensakuHTML
	case 1
	 
	case 2	'新規登録
		call ShinkiHTML
	case 3  '更新押下時
		call Jikkou
	end select
	
	end if
end sub
'------------------------------------------------------------------------------------------	
	
sub KensakuHTML
'***********************************************
'ファイル名	：sub kensakuHTML
'版数		：001
'機能概要	：検索＆更新時の結果表示ＨＴＭＬ
'引数		；無し
'戻り値		：無し
'備考		：
'更新履歴	；2001/08/02  Ver 001   by 宮城
'***********************************************
	gmyear = "'" & request("nendo") & "%'" 

	'データベース接続
	call cfConnectDatabase
	
	'データ存在チェック
	xStr ="select * from M_祝祭日 where 年月日 like " & gmyear
	objRS.Open xStr,objConn
	if err <> 0 then
		call csMsg(50,"","")		'エラーメッセージ
	end if
	if objRs.eof or objRs.bof then
		objRs.close			  '該当データ無し
		call cfCloseDatabase  '接続解除
		call shinkiHTML          '新規ＨＴＭＬへ
		exit sub
	end if
	
	%>
	<body onload="com.submit();">
	
    <form action="command.asp?gmCphase=0" name="com" target="header3" method="post" >
    </form>
      
     <form action="command.asp?gmCphase=5" name="com2" target="header3" method="post" > 
    </form>
     
    <form method="post" target="main" name="frmHoliday" action="main.asp?hidphase=3"> 
      
      <div id=divCopy align="center"></div>
      
      <table width="476" align="center">
        <tr>
          <td align="right">
            <div id=divSent>
		      <input type=button value=複写登録 style="height:25px;width:100px" onclick="com2.submit();javascript:copyHTML();" id=button1 name=button1>
            </div>
          </td>
        </tr>
      </table>
      
      <table align="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="474" height="42">
        <tr>
          <td height="14" bgcolor="<% = MASTER_TABLE_TITLE %>" width="252"><font color="white">祝祭日名称</font></td>
          <td height="14" bgcolor="<% = MASTER_TABLE_TITLE %>" width="206"><font color="white">日付</font></td> 
        </tr>
    <%
          for i = 0 to 19%>
            <tr>
		<%
	          if objRs.eof = true then%>
			      <td height="16" bgcolor="<% = MASTER_TABLE_FIELD %>" width="252"><input type="text" name="<%="T" & i%>" size="20" value="" maxlength="6"></td>
              <%else%>
			      <td height="16" bgcolor="<% = MASTER_TABLE_FIELD %>" width="252"><input type="text" name="<%="T" & i%>" size="20" value="<%=objrs("名称")%>" maxlength="6"></td>
	          <%end if%>
              <td height="16" bgcolor="<% = MASTER_TABLE_FIELD %>" width="206">
                  <select size="1" name="M<%= i%>">
		            <option selected></option>
          <%
                    for j = 1 to 12
			          if objRs.eof = false then
				        if j = month(objRs("年月日")) then
				          if j < 10 then%>
						    <option selected value=<%="0" & j%>><%="0" & j%></option>
			<%		      else%>
						    <option selected value=<%= j%>><%=j%></option>
			<%		      end if
				        else 
					      if j < 10 then%>
						    <option value=<%="0" & j%>><%="0" & j%></option>
			<%
					      else
			 %>
						    <option value=<%= j%>><%=j%></option>
			<%
					      end if
				        end if
			          else
				        if j < 10 then%>
					      <option value=<%="0" & j%>><%="0" & j%></option>
			<%
				        else
			 %>
					      <option value=<%= j%>><%=j%></option>
			<%
				        end if
			          end if
                    next%>
                  </select>月  
                  <select size="1" name="<%="D" & i%>">
		            <option selected></option>  
          <%
                    for j = 1 to 31
			          if objrs.eof = false then
				        if j = day(objRs("年月日")) then
					      if j < 10 then%>
						    <option selected value=<%="0" & j%>><%="0" & j%></option>
			<%		      else%>
						    <option selected value=<%= j%>><%= j%></option>
			<%		      end if
				        else          
					      if j < 10 then%>
						    <option value=<%="0" & j%>><%="0" & j%></option>
			<%
					      else
			 %>
						    <option value=<%= j%>><%=j%></option>
			<%
			        	  end if
			 	        end if
			          else
				        if j < 10 then%>
					      <option value=<%="0" & j%>><%="0" & j%></option>
			<%
				        else
			 %>
					      <option value=<%=j%>><%=j%></option>
			<%
				        end if
			          end if
                    next%>
                  </select>
            日 </td>
            </tr>
	<%
	      if objRs.eof = true then
	      else
		      objRs.movenext
	      end if
         next
	%>
	  </table>
	
	  <input type="hidden" name="actYear1" value="<%=request("nendo")%>">
	  <input type="hidden" name="gmPphase" value="0">
	  <input type="hidden" name="selectedT" value"">
	</form>
	</body>
  
	</html>
	<%
	'接続解除
	call cfCloseDatabase
end sub%>

<%sub ShinkiHTML
'***********************************************
'ファイル名	：sub ShinkiHTML
'版数		：001
'機能概要	：新規時ＨＴＭＬ
'引数		；無し
'戻り値		：無し
'備考		：
'更新履歴	；2001/08/02  Ver 001   by 宮城
'***********************************************
%>
<body onload="com.submit();">
  <form action="command.asp?gmCphase=2" name="com" target="header3" method="post" >
  </form>  
  <form method="post" target="main" name="frmHoliday" action="main.asp">
  <center>
  <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="474" height="42">
    <tr>
      <td height="14" bgcolor="<% = MASTER_TABLE_TITLE %>" width="252"><font color="white">祝祭日名称</font></td>
      <td height="14" bgcolor="<% = MASTER_TABLE_TITLE %>" width="206"><font color="white">日付</font></td>
    </tr>
     <%
    for i = 0 to 19%>
    <tr>
		<td height="16" bgcolor="<% = MASTER_TABLE_FIELD %>" width="252"><input type="text" name="<%="T" & i%>" size="20" value="" maxlength="6"></td>
	  <td height="16" bgcolor="<% = MASTER_TABLE_FIELD %>" width="206">
      <select size="1" name="M<%= i%>">
		 <option selected></option>
          <%
          for j = 1 to 12
				if j < 10 then%>
					<option value=<%="0" & j%>><%="0" & j%></option>
			<%
				else
			 %>
					<option value=<%= j%>><%=j%></option>
			<%
				end if
          next%>
      </select>月
      <select size="1" name="<%="D" & i%>">
		  <option selected></option>  
          <%
          for j = 1 to 31
				if j < 10 then%>
					<option value=<%="0" & j%>><%="0" & j%></option>
			<%
				else
			 %>
					<option value=<%=j%>><%=j%></option>
			<%
				end if
          next%>
      </select> 
      日</td>  
    </tr>
    <%
    next	
	%>
	</table>  
  </center>
  <input type="hidden" name="actYear1" value=<%=request("nendo")%>>
  <input type="hidden" name="gmPphase" value="2">
  <input type="hidden" name="selectedT" value"">
  <input type="hidden" name="hidphase"  value="3"> 
  </form>
</body>  
  
</html>
<%
end sub%>  

<%
sub Jikkou
'***********************************************
'ファイル名	：sub jikkou
'版数		：001
'機能概要	：データ入力処理（削除・登録）
'引数		；無し
'戻り値		：無し
'備考		：
'更新履歴	；2001/08/02  Ver 001   by 宮城
'***********************************************
	dim gmMeisyo	'入力名称用変数
	dim flag		'エラーフラグ
	dim gmYear      '選択年
	dim actYear		'入力年
	dim actMonth	'入力月
	dim actDay		'入力日
	dim gmGphase	'新規・更新判断用
	dim gmYMD
	
	gmGphase = request("gmPphase") 
	
	if request("copySaki") <> "" then	
		actYear = request("copySaki")  '複写
	else 
		actYear = request("actyear1")  '通常更新・新規
	end if
	
	gmYear  = "'" & actYear & "%'"
	
	on error resume next
	flag = true                'エラーフラグＴＲＵＥ
		
	call cfConnectDatabase     'データベース接続 
	objConn.begintrans         'トランザクション開始
	
							   'データ存在チェック
	xStr ="select * from M_祝祭日 where 年月日 like " & gmyear
	objRS.Open xStr,objConn
	
			
	if obJRS.eof or obJRS.bof then
		objRS.close
	else						'更新時既存データ削除
		objRS.close
		if gmGphase = 0 then
			xstr ="delete from M_祝祭日 where 年月日 like " & gmyear
			objConn.execute xStr
		else					'新規時既存データ有り（エラー）
			call chk()
			exit sub	
		end if
	end if
		
	i = 0
	do until i = 20					'テーブルへデータ入力
		gmMeisyo = request("T" & i)
		if  gmMeisyo = "" or  isnull(gmMeisyo) then
		else
		  actMonth = request("M" & i)
		  actDay   = request("D" & i)
		  gmYMD = actYear & "/" & actMonth & "/" & actDay
			xStr ="INSERT INTO M_祝祭日 (" & _
	      " 年月日" & _
	      ",名称" & _
	      ",ﾕｰｻﾞID" & _
	      ",更新日付" & _
		  ") VALUES (" & _
		  "'" & gmYMD & "'" & _
		  ",'" & gmMeisyo & "'" & _
		  ",'" & Session("LogonID") & "'" & _
		  ",'" & cfSetdatetime() & "')"

		  objConn.execute xStr
		  if err <> 0 then
			  flag = false	
			  exit do
		  end if
		end if
		i = i + 1	
	loop
	objConn.close
	
	if flag = true then         'エラーフラグチェック
		objConn.committrans     'トランザクション処理成功
		call chk(i)
	else
		objConn.RollBackTrans   'トランザクション処理失敗--ロールバック
		gmGphase = gmGphase + 90
	end if
	
	if request("copySaki") <> "" then       '複写時完了メッセージ
		gmGphase = gmGphase + 10
	end if
	
	gmYear = request("actyear1")
	
	call csMsg(gmGphase,actYear,gmYear)		'処理完了メッセージ
	call cfCloseDatabase		'接続解除
	
	gmGphase = ""
	gmphase = ""
	actYear = ""
	actMonth = ""
	actDay = ""
	
end sub%>


<%sub csMsg(msgnum,msgYear,copYear)
'***********************************************
'ファイル名	：sub csMsg
'版数		：001
'機能概要	：処理後ＭＳＧＨＴＭＬ
'引数		：新規・更新判断変数(gmGphase),登録年度
'戻り値		：無し
'備考		：
'更新履歴	；2001/08/02  Ver 001   by 宮城
'***********************************************
dim apstrMsg

	select case msgnum
	case 0
		apstrMsg = "" & msgYear & "年分の更新が終了しました。"
	case 10
		apstrMsg = "" & copYear & "年分を" & msgYear & "年分に複写しました。"
	case 2
		apstrMsg = "" & msgYear & "年分の新規登録が終了しました。"	
	case 90
		apstrMsg = "更新時データベースエラー （管理者に連絡して下さい。）"
	case 92
		apstrMsg = "新規登録時データベースエラー （管理者に連絡して下さい。）"
	case 50
		apstrMsg = "データベースエラー  （管理者に連絡して下さい。）"	
	end select
	%>
	<body onload="com.submit();">
	<form action="command.asp" name="com" target="header3" method="post" >
	<!--<%if msgnum = 10 then%>
		<center>
		<a href="javascript:parent.main.listind(<%=request("selectedT")%>);">複写された<%=msgYear%>年のデータ表示</a>
		</center>
	<%end if%>-->
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
		<input type="hidden" name="gmPphase" value=''>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="nendo" value="<%=msgYear%>">
		<input type="hidden" name="gmCphase" value="5">
	</form>
	</body>
	</html>
<%end sub%>

<%sub chk()
'***********************************************
'ファイル名	：sub chk
'版数		：001
'機能概要	：新規時エラーＨＴＭＬ
'引数		；無し
'戻り値		：無し
'備考		：
'更新履歴	；2001/08/02  Ver 001   by 宮城
'***********************************************
%>
<body onload="com.submit();">
	<form action="command.asp" name="com" target="header3" method="post" >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong>他のユーザにより該当年のデータは既に登録されています。</strong></font>
				</center></td></tr>
	</table>
	<input type="hidden" name="gmCphase" value="5">
	</form>
</body>
</html>
<%end sub%>

