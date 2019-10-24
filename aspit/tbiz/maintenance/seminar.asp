<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maintenance/seminar.asp
'*  版数　　　　　: 001
'*  機能概要　　　: セミナーのメンテ画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrSeminar()
	Dim apintSeminarCnt
	
	Dim apintPhase
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apintHyojiFlg

	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = cfSetDateTime()
	
	apintUpdateFlg = request("hidUpdateFlg")
	
	apintErrorFlg = 0
	
	if trim(request("hidPhase"))="1" then
		if apintUpdateFlg = "1" then
			'更新処理
			call afUpdateSeminar()
		else
			'登録処理
			call afInsertSeminar()
		end if
	end if

	'コメント,トピックスデータ取得
	if afGetData() = false then
		exit sub
	end if

	'HTML編集
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>

<%
function afInsertSeminar()
'************************************************************************
'*  関数名　　: afInsertSeminar() 
'*  機能概要　: セミナー情報登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCd
Dim xTemp()
Dim xCnt
Dim xStart
Dim xEnd 

	on error resume next
	
	'CD取得
	xSql="select isnull(max(管理CD),0) + 1 from BZ_品質管理ｾﾐﾅｰ案内 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afInsertSeminar(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		exit function 
	case SQL_SUCCESS
	case SQL_DATA_NONE
	end select
	
	xStart = request("selSeminarStartYear") & "/" & request("selSeminarStartMonth") & "/" & request("selSeminarStartDay")
	xEnd = request("selSeminarEndYear") & "/" & request("selSeminarEndMonth") & "/" & request("selSeminarEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if
	
	objConn.BeginTrans
	
	xSql="insert into BZ_品質管理ｾﾐﾅｰ案内 ("
	xSql = xSql & "管理CD,コメント,表示開始日,表示終了日,表示ﾌﾗｸﾞ,ﾌｧｲﾙ,ﾌｧｲﾙ名,表示資料名,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") select "
	xSql = xSql & xTemp(0,0) & ",'" & request("txtSeminar") & "'," 
	xSql = xSql & "'" & xStart & "','" & xEnd & "'," & request("rdoSeminarDisp") & ","
	if trim(request("hidFileInsertTime")) <> "" then
		xSql = xSql & "WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル,"
		xSql = xSql & "WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル名,"
	else
		xSql = xSql & "null,'',"
	end if	
	xSql = xSql & "'" & request("txtDocNm") & "','','" & apstrSysDate & "'"
	if trim(request("hidFileInsertTime")) <> "" then
		xSql = xSql & "from "
		xSql = xSql & "(select * from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
		xSql = xSql & "    where sessionID='" & session.SessionID  & "' "
		xSql = xSql & "      and 作成日時='" & request("hidFileInsertTime") & "') WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	end if
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertSeminar(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	else
		'成功時→新規登録モードで開く
		apintUpdateFlg = 0
		objConn.CommitTrans	
	end if

end function
%>

<%
function afUpdateSeminar()
'************************************************************************
'*  関数名　　: afUpdateSeminar() 
'*  機能概要　: セミナー情報更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xStart
Dim xEnd

	on error resume next
	
	afUpdateSeminar = false

	objConn.BeginTrans

	xStart = request("selSeminarStartYear") & "/" & request("selSeminarStartMonth") & "/" & request("selSeminarStartDay")
	xEnd = request("selSeminarEndYear") & "/" & request("selSeminarEndMonth") & "/" & request("selSeminarEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if	

	xSql="update BZ_品質管理ｾﾐﾅｰ案内 set "
	xSql = xSql & " 管理CD=" & request("hidSeminarCd") 
	xSql = xSql & ",コメント='" & request("txtSeminar") & "'"
	xSql = xSql & ",表示開始日='" & xStart & "'"
	xSql = xSql & ",表示終了日='" & xEnd & "'"
	xSql = xSql & ",表示ﾌﾗｸﾞ=" & request("rdoSeminarDisp")
	xSql = xSql & ",表示資料名='" & request("txtDocNm") & "'"
	if trim(request("hidFileInsertTime")) <> "" then
		if trim(request("hidFileNm")) = "" then
			xSql = xSql & ",ﾌｧｲﾙ=null"
			xSql = xSql & ",ﾌｧｲﾙ名=''"
		else
			xSql = xSql & ",ﾌｧｲﾙ=WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル"
			xSql = xSql & ",ﾌｧｲﾙ名=WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル名"
		end if
	end if
	xSql = xSql & ",ﾕｰｻﾞID=''"
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	if trim(request("hidFileInsertTime")) <> "" then
		xSql = xSql & "from "
		xSql = xSql & "(select * from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
		xSql = xSql & "    where sessionID='" & session.SessionID  & "' "
		xSql = xSql & "      and 作成日時='" & request("hidFileInsertTime") & "') WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ "
	end if	
	xSql = xSql & "where 管理CD=" & request("hidSeminarCd")
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afUpdateSeminar(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		objConn.RollbackTrans
	else
		'成功時→新規登録モードで開く
		apintUpdateFlg = 0
		objConn.CommitTrans			
	end if

	afUpdateSeminar = true
	
end function
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  機能概要　: セミナー情報取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
Dim xSql

	afGetData = false
		
	'コメント
	xSql = "select 管理CD,コメント,表示開始日,表示終了日,表示ﾌﾗｸﾞ,"
	xSql = xSql & " case when 表示ﾌﾗｸﾞ=1 and 表示開始日 <='" & left(apstrSysDate,10)& "' and (表示終了日='' or 表示終了日>='" & left(apstrSysDate,10)& "')" 
	xSql = xSql & " then '掲載中' else '非掲載' end,ﾌｧｲﾙ名,表示資料名 "
	xSql = xSql & "from BZ_品質管理ｾﾐﾅｰ案内 "
	if trim(request("rdoSeminarAll")) <>"1" then  '本日時点
		xSql = xSql & "where 表示開始日<='" & left(apstrSysDate,10)& "' "
		xSql = xSql & "  and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='')"		
	end if	
	xSql = xSql & " order by 表示開始日"
	
	Select Case cfMkArraySearchData(xSql,apintSeminarCnt,apstrSeminar,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	case SQL_SUCCESS
	end select
	
	afGetData = true

end function
%>

<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDisabled
Dim xSeminarStartY
Dim xSeminarStartM
Dim xSeminarStartD
Dim xSeminarEndY
Dim xSeminarEndM
Dim xSeminarEndD
Dim xSeminar
Dim xSeminarDisp
Dim xFileNm
Dim xDocNm

on error resume next

if apintUpdateFlg <> "1" and apintErrorFlg = 0 then
	'登録・更新成功時→クリア
	xSeminar=""
	xSeminarStartY=left(apstrSysDate,4)
	xSeminarStartM=mid(apstrSysDate,6,2)
	xSeminarStartD=mid(apstrSysDate,9,2)
	xSeminarEndY=""
	xSeminarEndM=""
	xSeminarEndD=""
	xSeminarDisp="1"
	xFileNm=""
	xDocNm=""
else
	xSeminar=request("txtSeminar")
	if trim(request("selSeminarStartYear"))= "" then
		xSeminarStartY = left(apstrSysDate,4)
		xSeminarStartM = mid(apstrSysDate,6,2)
		xSeminarStartD = mid(apstrSysDate,9,2)
	else
		xSeminarStartY = request("selSeminarStartYear")
		xSeminarStartM = request("selSeminarStartMonth")
		xSeminarStartD = request("selSeminarStartDay")
	end if		
	xSeminarEndY = request("selSeminarEndYear")
	xSeminarEndM = request("selSeminarEndMonth") 
	xSeminarEndD = request("selSeminarEndDay") 
	xSeminarDisp = trim(request("rdoSeminarDisp"))	
	xFileNm = request("hidFileNm")
	xDocNm  = request("txtDocNm")

end if
%>
<%select case apintErrorFlg %>
<%case 1 %>
<body onload="alert('登録・更新処理が失敗しました')" leftmargin="10px">
<%case else%>
<body>
<%end select%>
<form action="" method="POST" name="frmContent" target="fraContent" onsubmit="return false">
<table height="10px">
	<tr>
		<td><img src="../image/indexBlue.gif" width="10px" height="20px"></td>
		<td class="fontTitle">セミナーのお知らせ管理</td>
	</tr>
	<tr>
		<td></td>
		<td class="fontComment">セミナーのお知らせのメンテナンスを行います。<br>
			<hr width="700px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" height="30px">
	<tr valign="top">
		<td>
			<table class="tblShinki" border =1>
				<tr>
					<td class="tblShinki">&nbsp;
						<a href="javascript:afjShikiModeSeminar()">
							新規登録
						</a>&nbsp;		
					</td>		
				</tr>
			</table>
		</td>
		<td align="right">
			<%if trim(request("rdoSeminarAll")) <>"1" then%>
			<input type="radio" name="rdoSeminarAll" value="0" 
				onclick="frmContent.action='seminar.asp';frmContent.submit();" checked>本日時点
			<input type="radio" name="rdoSeminarAll" value="1" 
				onclick="frmContent.action='seminar.asp';frmContent.submit();">全データ
			<%else%>
			<input type="radio" name="rdoSeminarAll" value="0" 
				onclick="frmContent.action='seminar.asp';frmContent.submit();">本日時点
			<input type="radio" name="rdoSeminarAll" value="1" 
				onclick="frmContent.action='seminar.asp';frmContent.submit();" checked>全データ
			<%end if%>
		</td>
	</tr>	
</table>

<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" class="tblBase">
	<tr align="center">
		<td class="tdHeadGray" width="320px">コメント内容</td>
		<td class="tdHeadGray" width="150px">表示資料名</td>
		<td class="tdHeadGray" width="85px">表示開始日</td>
		<td class="tdHeadGray" width="85px">表示終了日</td>
		<td class="tdHeadGray" width="55px">掲載状況</td>
	</tr>
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<div id="Layer_List" style="position:relative; width:740px; height:103px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow-y:scroll;">
	<table width="720px" class="tblBase">
		<%for xIdx = 0 to apintSeminarCnt-1%>
		<tr>
			<td class="tdFieldWhite" width="320px">
				<a href="javascript:asjUpdateMode(
							'<%=apstrSeminar(0,xIdx)%>',
							'<%=replace(replace(replace(apstrSeminar(1,xIdx),"\","\\"),vbcrlf,"\n"),"""","&quot;")%>',
							'<%=apstrSeminar(2,xIdx)%>',
							'<%=apstrSeminar(3,xIdx)%>',
							'<%=apstrSeminar(4,xIdx)%>',
							'<%=apstrSeminar(6,xIdx)%>',
							'<%=apstrSeminar(7,xIdx)%>');">
					<%=apstrSeminar(1,xIdx)%>
				</a>
			</td>
			<td class="tdFieldWhite" width="150px" align="left">			
				<%=apstrSeminar(7,xIdx)%>
			</td>			
			<td class="tdFieldWhite" width="85px" align="center">			
				<%=apstrSeminar(2,xIdx)%>
			</td>
			<td class="tdFieldWhite" width="85px" align="center">
				<%=apstrSeminar(3,xIdx)%>
			</td>
			<td class="tdFieldWhite" width="55px" align="center">
				<%=apstrSeminar(5,xIdx)%>
			</td>
		</tr>		
		<%next%>		
	</table>
</div>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<!--入力部-->
<table width="720px" class="tblBase">
	<input type="hidden" name="hidSeminarCd" value="<%=request("hidSeminarCd")%>">
	<tr>
		<td class="tdHeadBlue" width="180px">コメント内容</td>
		<td class="tdFieldBlue">
			<textarea name="txtSeminar" style="width:500px;height:62px" maxlength="100"><%=xSeminar%></textarea>		
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px">表示開始日</td>
		<td class="tdFieldBlue">
			<select name="selSeminarStartYear">
				<%for xIdx = ccur(xSeminarStartY)-1 to ccur(xSeminarStartY)+1%>
					<%if ccur(xSeminarStartY)=xIdx then%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 年&nbsp;		
				<select name="selSeminarStartMonth">
				<%for xIdx = 1 to 12%>
					<%if ccur(xSeminarStartM)=xIdx then%>
					<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 月&nbsp;		
				<select name="selSeminarStartDay">
				<%for xIdx = 1 to 31%>
					<%if ccur(xSeminarStartD)=xIdx then%>
					<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 日
			</select>	
		</td>		
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px">表示終了日</td>
		<td class="tdFieldBlue">
			<select name="selSeminarEndYear">
		<%if trim(xSeminarEndY) <>"" then%>
				<option value="">
			<%for xIdx = ccur(xSeminarEndY)-1 to ccur(xSeminarEndY)+1%>
				<%if ccur(xSeminarEndY)=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
		<%else%>
				<option value="">
			<%for xIdx = ccur(xSeminarStartY)-1 to ccur(xSeminarStartY)+1%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<%next%>
		<%end if%>
			</select> 年&nbsp;		
			<select name="selSeminarEndMonth">			
				<option value="">
			<%for xIdx = 1 to 12%>
				<%if trim(xSeminarEndM)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>		
			</select> 月&nbsp;		
			<select name="selSeminarEndDay">							
				<option value="">
			<%for xIdx = 1 to 31%>
				<%if trim(xSeminarEndD)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>	
			</select> 日					
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">表示資料名</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtDocNm" value="<%=xDocNm%>" maxlength="50" style="width:200px">
		</td>
	</tr>	
	
	<tr>
		<td class="tdHeadBlue" width="180px">表示</td>
		<td class="tdFieldBlue">
			<%if xSeminarDisp<>"0" then%>
			<input type="radio" name="rdoSeminarDisp" value="1" checked>表示
			<input type="radio" name="rdoSeminarDisp" value="0">非表示
			<%else%>
			<input type="radio" name="rdoSeminarDisp" value="1">表示
			<input type="radio" name="rdoSeminarDisp" value="0" checked>非表示
			<%end if%>
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">アップロードファイル</td>
		<td class="tdFieldBlue">
			<input type="hidden" name="hidFileNm" value="<%=xFileNm%>">
			<table cellpadding=0 cellspacing=0 width="100%">
				<tr height="23px">
					<td><a id="idSeminarFile">
						<%if xFileNm <> "" then%>					
							<%=xFileNm%>						
						<%else%>
							<iframe name="iframeSeminar" src="file.asp?hidChuFlg=99999" scrolling="no" frameborder="0" 
							 width=100% height=100% marginheight=0 marginwidth=0 framespacing=0>
							</iframe>
						<%end if%>						
					</a></td>
					<td width="50px">
						<input type="button" name="btnClr" style="width:50px;height:20px" value="クリア" onclick="hidFileFlg.value='';afjSeminarFileHtml('');">
					</td>					
				</tr>
			</table>			
		</td>
	</tr>
</table>	
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px">
<%if trim(apintUpdateFlg) <> "1" then%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" onclick="reset();afjSeminarFileHtml('<%=xFileNm%>')" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgInsert" src="../image/btnInsert.gif" width="100px" height="35px" onclick="afjJikkoSeminar()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgInsert,'btnInsertOn')" onMouseOut="asjMouseEvent(imgInsert,'btnInsert')">
		</td>
	</tr>
<%else%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" onclick="reset();afjSeminarFileHtml('<%=xFileNm%>')" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgUpdate" src="../image/btnUpdateS.gif" width="100px" height="35px" onclick="afjJikkoSeminar()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdateS')">
		</td>
	</tr>
<%end if%>	
</table>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>

<script Language="JavaScript">
<!--
//更新モードへ
function asjUpdateMode(vCd,vSeminar,vStart,vEnd,vDispFlg,vFileNm,vDocNm){
	frmContent.hidSeminarCd.value=vCd;
	frmContent.txtSeminar.value=vSeminar;
	
	frmContent.selSeminarStartYear.value=vStart.substring(0,4);
	frmContent.selSeminarStartMonth.value=vStart.substring(5,7);
	frmContent.selSeminarStartDay.value=vStart.substring(8,10)	;
	
	if (vEnd=="") {
		frmContent.selSeminarEndYear.value='';
		frmContent.selSeminarEndMonth.value='';
		frmContent.selSeminarEndDay.value='';
	}else{
		frmContent.selSeminarEndYear.value=vEnd.substring(0,4);
		frmContent.selSeminarEndMonth.value=vEnd.substring(5,7);
		frmContent.selSeminarEndDay.value=vEnd.substring(8,10);
	}
	if (vDispFlg=="1") {
		frmContent.rdoSeminarDisp[0].checked=true;
	}else{
		frmContent.rdoSeminarDisp[1].checked=true;
	}
	frmContent.hidFileNm.value=vFileNm
	frmContent.txtDocNm.value=vDocNm
	frmContent.hidUpdateFlg.value="1";
	frmContent.action ="seminar.asp";
	frmContent.submit();
}
//新規モードへ
function afjShikiModeSeminar(){
	frmContent.hidSeminarCd.value='';
	frmContent.hidSeminarCd.value='';
	frmContent.txtSeminar.value='';
	
	frmContent.selSeminarStartYear.value=<%=left(apstrSysDate,4)%>
	frmContent.selSeminarStartMonth.value=<%=mid(apstrSysDate,6,2)%>
	frmContent.selSeminarStartDay.value=<%=mid(apstrSysDate,9,2)%>
	
	frmContent.selSeminarEndYear.value='';
	frmContent.selSeminarEndMonth.value='';
	frmContent.selSeminarEndDay.value='';
	frmContent.rdoSeminarDisp[0].checked=true;
	frmContent.txtDocNm.value='';
	
	frmContent.hidUpdateFlg.value="0";
	frmContent.action ="seminar.asp";
	frmContent.submit();
}

//登録・更新 実行
function afjJikkoSeminar(){

	//入力チェック
	if (csFuncIsBlank(frmContent.txtSeminar,"コメント内容")==false){return false};
	if (csFuncChkLength(frmContent.txtSeminar,500)==false){return false};
	
	<% csChkDate "frmContent.selSeminarStartYear","frmContent.selSeminarStartMonth","frmContent.selSeminarStartDay" %>
	if ((frmContent.selSeminarEndYear.value=='' && frmContent.selSeminarEndMonth.value=='' && frmContent.selSeminarEndDay.value=='')==false){
		<% csChkDate "frmContent.selSeminarEndYear","frmContent.selSeminarEndMonth","frmContent.selSeminarEndDay" %>
		<% csDatecompare "frmContent.selSeminarStartYear","frmContent.selSeminarStartMonth","frmContent.selSeminarStartDay","frmContent.selSeminarEndYear","frmContent.selSeminarEndMonth","frmContent.selSeminarEndDay" %>
	}
	if ((frmContent.hidFileNm.value=='' && iframeSeminar.frmFileUpload.inputFile.value=='')==false){
		if (csFuncIsBlank(frmContent.txtDocNm,"表示資料名")==false){return false};
		if (csFuncChkLength(frmContent.txtDocNm,50)==false){return false};
	}
	if (frmContent.txtDocNm.value!=''){
		if (frmContent.hidFileNm.value=='' && iframeSeminar.frmFileUpload.inputFile.value==''){
			alert("アップロードするファイルを指定してください");
			return false;
		}
	}
	frmContent.hidPhase.value="1"
	frmContent.action ="seminar.asp";
	if (frmContent.hidFileFlg.value==''){
		iframeSeminar.frmFileUpload.submit()
	}else{
		frmContent.submit()
	}
}

//ファイル部表示切替
function afjSeminarFileHtml(vFlg){

	if (vFlg==''){
		idSeminarFile.innerHTML='<iframe name="iframeSeminar" src="file.asp?hidChuFlg=99999" scrolling="no" frameborder="0" width=100% height=100% marginheight=0 marginwidth=0 framespacing=0></iframe>'
		frmContent.hidFileNm.value=''
	}else{		
		idSeminarFile.innerHTML=vFlg
		frmContent.hidFileNm.value=vFlg
	}
}

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}


<% 
call csFuncIsBlank 
call csFuncChkLength
%>

//-->
</script>
<input type="hidden" name="hidPhase" value="0">
<input type="hidden" name="hidUpdateFlg" value="<%=apintUpdateFlg%>">
<input type="hidden" name="hidFileInsertTime" value="">
<input type="hidden" name="hidFileFlg" value="<%=xFileNm%>">
</form>

</body>
</html>
<%end sub%>

<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>