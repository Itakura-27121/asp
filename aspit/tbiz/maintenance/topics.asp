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
'*  ファイル名　  : maintenance/topics.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コメント、トピックスのメンテ画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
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
	Dim apstrComment()
	Dim apintCommentCnt
	Dim apstrTopics()
	Dim apintTopicsCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apintPhase
	Dim apintCommentUpdateFlg
	Dim apintTopicsUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apintHyojiFlg

	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = cfSetDateTime()
	
	apintCommentUpdateFlg = request("hidCommentUpdateFlg")
	apintTopicsUpdateFlg  = request("hidTopicsUpdateFlg")
	
	apintErrorFlg = 0
	
	select case trim(request("hidTopicsFlg"))
	case "0" 'コメント部の登録or更新ボタン押下時

		if apintCommentUpdateFlg = "1" then
			'更新処理
			call afUpdateComment()
		else
			'登録処理
			call afInsertComment()
		end if

	case "1" 'トピックス部の登録or更新ボタン押下時
		if apintTopicsUpdateFlg = "1" then
			'更新処理
			call afUpdateTopics()
		else
			'登録処理
			call afInsertTopics()
		end if			
	end select
 	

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
function afInsertComment()
'************************************************************************
'*  関数名　　: afInsertComment() 
'*  機能概要　: コメント登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCd
Dim xTemp()
Dim xCnt
Dim xStart
Dim xEnd 

	on error resume next
	

	'CD取得
	xSql="select isnull(max(管理CD),0) + 1 from BZ_品質管理ｺﾒﾝﾄ "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afInsertComment(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		exit function 
	case SQL_SUCCESS
	case SQL_DATA_NONE
	end select
	
	xStart = request("selCommentStartYear") & "/" & request("selCommentStartMonth") & "/" & request("selCommentStartDay")
	xEnd = request("selCommentEndYear") & "/" & request("selCommentEndMonth") & "/" & request("selCommentEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if
	
	objConn.BeginTrans
	
	'他のﾌﾗｸﾞを0にUPDATE
	if trim(request("rdoCommentDisp"))="1" then
		xSql="update BZ_品質管理ｺﾒﾝﾄ set "
		xSql = xSql & " 表示ﾌﾗｸﾞ = 0 "
		xSql = xSql & ",更新日付 = '" & apstrSysDate & "'"
		xSql = xSql & " where 表示ﾌﾗｸﾞ=1"
		if xEnd<>"" then
			xSql = xSql & " and not(表示開始日<'" & xStart & "' and 表示終了日>'" & xEnd & "' and 表示終了日<>'')"
		else
			xSql = xSql & " and 表示終了日>='" & xEnd & "'"
		end if
		objConn.EXECUTE xSql

		if err <> 0 then
			apintErrorFlg = 1
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsertComment(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
			exit function 
		end if
	
	end if
	
	xSql="insert into BZ_品質管理ｺﾒﾝﾄ ("
	xSql = xSql & "管理CD,コメント,表示開始日,表示終了日,表示ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") values ("
	xSql = xSql & xTemp(0,0) & ",'" & request("txtComment") & "'," 
	xSql = xSql & "'" & xStart & "','" & xEnd & "'," 
	xSql = xSql & request("rdoCommentDisp") & ",'','" & apstrSysDate & "')"
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertComment(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	else
		'成功時→新規登録モードで開く
		apintCommentUpdateFlg = 0
		objConn.CommitTrans	
	end if

end function
%>
<%
function afUpdateComment()
'************************************************************************
'*  関数名　　: afUpdateComment() 
'*  機能概要　: コメント更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xStart
Dim xEnd

	on error resume next
	
	afUpdateComment = false

	objConn.BeginTrans


	xStart = request("selCommentStartYear") & "/" & request("selCommentStartMonth") & "/" & request("selCommentStartDay")
	xEnd = request("selCommentEndYear") & "/" & request("selCommentEndMonth") & "/" & request("selCommentEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if	

	'他のﾌﾗｸﾞを0にUPDATE
	if trim(request("rdoCommentDisp"))="1" then
		xSql="update BZ_品質管理ｺﾒﾝﾄ set "
		xSql = xSql & " 表示ﾌﾗｸﾞ = 0 "
		xSql = xSql & ",更新日付 = '" & apstrSysDate & "'"
		xSql = xSql & " where 表示ﾌﾗｸﾞ=1"
		if xEnd<>"" then
			xSql = xSql & " and not(表示開始日>'" & xEnd & "' or 表示終了日<'" & xStart & "' and 表示終了日<>'')"
		else
			xSql = xSql & " and not(表示終了日<'" & xStart & "'  and 表示終了日<>'')"
		end if
	
		objConn.EXECUTE xSql

		if err <> 0 then
			apintErrorFlg = 1
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateComment(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
			exit function 
		end if
	
	end if

	xSql="update BZ_品質管理ｺﾒﾝﾄ set "
	xSql = xSql & " 管理CD=" & request("hidCommentCd") 
	xSql = xSql & ",コメント='" & request("txtComment") & "'"
	xSql = xSql & ",表示開始日='" & xStart & "'"
	xSql = xSql & ",表示終了日='" & xEnd & "'"
	xSql = xSql & ",表示ﾌﾗｸﾞ='" & request("rdoCommentDisp") & "'"	
	xSql = xSql & ",ﾕｰｻﾞID=''"
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	xSql = xSql & "where 管理CD=" & request("hidCommentCd")
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afUpdateComment(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		objConn.RollbackTrans
	else
		'成功時→新規登録モードで開く
		apintCommentUpdateFlg = 0
		objConn.CommitTrans			
	end if

	
	afUpdateComment = true
end function
%>
<%
function afInsertTopics()
'************************************************************************
'*  関数名　　: afInsertTopics() 
'*  機能概要　: トピックス登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCd
Dim xTemp()
Dim xCnt
Dim xStart
Dim xEnd 

	on error resume next
	
	'CD取得
	xSql="select isnull(max(管理CD),0) + 1 from BZ_品質管理ﾄﾋﾟｯｸｽ "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afInsertTopics(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		exit function 
	case SQL_SUCCESS
	case SQL_DATA_NONE
	end select
	
	xStart = request("selTopicsStartYear") & "/" & request("selTopicsStartMonth") & "/" & request("selTopicsStartDay")
	xEnd = request("selTopicsEndYear") & "/" & request("selTopicsEndMonth") & "/" & request("selTopicsEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if
	
	objConn.BeginTrans
		
	xSql="insert into BZ_品質管理ﾄﾋﾟｯｸｽ ("
	xSql = xSql & "管理CD,日付,トピックス,表示開始日,表示終了日,表示ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") values ("
	xSql = xSql & xTemp(0,0) & ",'" & request("selTopicsDateYear") & "/" & request("selTopicsDateMonth") & "/" & request("selTopicsDateDay") & "',"
	xSql = xSql & "'" & request("txtTopics") & "','" & xStart & "','" & xEnd & "'," 
	xSql = xSql & request("rdoTopicsDisp") & ",'','" & apstrSysDate & "')"
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertTopics(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	else
		'成功時→新規登録モードで開く
		apintTopicsUpdateFlg = 0
		objConn.CommitTrans	
	end if

end function
%>
<%
function afUpdateTopics()
'************************************************************************
'*  関数名　　: afUpdateTopics() 
'*  機能概要　: トピックス更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xStart
Dim xEnd

	on error resume next
	
	afUpdateTopics = false

	objConn.BeginTrans

	xStart = request("selTopicsStartYear") & "/" & request("selTopicsStartMonth") & "/" & request("selTopicsStartDay")
	xEnd = request("selTopicsEndYear") & "/" & request("selTopicsEndMonth") & "/" & request("selTopicsEndDay")
	if xEnd = "//" then
		xEnd = ""
	end if

	xSql="update BZ_品質管理ﾄﾋﾟｯｸｽ set "
	xSql = xSql & " 管理CD=" & request("hidTopicsCd") 
	xSql = xSql & ",日付='" & request("selTopicsDateYear") & "/" & request("selTopicsDateMonth") & "/" & request("selTopicsDateDay") & "'"
	xSql = xSql & ",トピックス='" & request("txtTopics") & "'"
	xSql = xSql & ",表示開始日='" & xStart & "'"
	xSql = xSql & ",表示終了日='" & xEnd & "'"
	xSql = xSql & ",表示ﾌﾗｸﾞ='" & request("rdoTopicsDisp") & "'"	
	xSql = xSql & ",ﾕｰｻﾞID=''"
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	xSql = xSql & "where 管理CD=" & request("hidTopicsCd")
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 1
		call csOutputLogTxt(err.number, "afUpdateTopics(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		objConn.RollbackTrans
	else
		'成功時→新規登録モードで開く
		apintTopicsUpdateFlg = 0
		objConn.CommitTrans			
	end if

	
	afUpdateTopics = true
end function
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  機能概要　: コメント、トピックス取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
	afGetData = false
	
	apintDaiBunrui = request("hidDaiBunruiCd")
	
	'コメント
	xSql = "select 管理CD,コメント,表示開始日,表示終了日,表示ﾌﾗｸﾞ,"
	xSql = xSql & " case when 表示ﾌﾗｸﾞ=1 and 表示開始日 <='" & left(apstrSysDate,10)& "' and (表示終了日='' or 表示終了日>='" & left(apstrSysDate,10)& "')" 
	xSql = xSql & " then '掲載中' else '非掲載' end "
	xSql = xSql & "from BZ_品質管理コメント "
	if trim(request("rdoCommentAll")) <>"1" then  '本日時点
		xSql = xSql & "where 表示開始日<='" & left(apstrSysDate,10)& "' "
		xSql = xSql & "  and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='')"		
	end if	
	xSql = xSql & "order by 表示開始日 desc, 表示終了日"	
	
	Select Case cfMkArraySearchData(xSql,apintCommentCnt,apstrComment,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	case SQL_SUCCESS
	end select
	
	'ﾄﾋﾟｯｸｽ
	xSql = "select 管理CD,日付,トピックス,表示開始日,表示終了日,表示ﾌﾗｸﾞ,"
	xSql = xSql & " case when 表示ﾌﾗｸﾞ=1 and 表示開始日 <='" & left(apstrSysDate,10)& "' and (表示終了日='' or 表示終了日>='" & left(apstrSysDate,10)& "')" 
	xSql = xSql & " then '掲載中' else '非掲載' end "
 	xSql = xSql & "from BZ_品質管理ﾄﾋﾟｯｸｽ "
	if trim(request("rdoTopicsAll")) <>"1" then  '本日時点
		xSql = xSql & "where 表示開始日<='" & left(apstrSysDate,10)& "' "
		xSql = xSql & "  and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='')"		
	
	end if	
	xSql = xSql & "order by 表示開始日 desc, 表示終了日"	
	
	Select Case cfMkArraySearchData(xSql,apintTopicsCnt,apstrTopics,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(topics.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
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
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<%select case apintErrorFlg %>
<%case 1 %>
<body onload="alert('登録・更新処理が失敗しました')" leftmargin="10px">
<%case else%>
<body>
<%end select%>
<table height="10px">
	<tr>
		<td><img src="../image/indexBlue.gif" width="10px" height="20px"></td>
		<td class="fontTitle">トピックス管理</td>
	</tr>
	<tr>
		<td></td>
		<td class="fontComment">トップ画面に表示するコメントおよびトピックス情報をメンテナンスします。<br>
			<hr width="700px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<form action method="POST" name="frmContent" target="fraContent" onsubmit="return false">
<table class="tblShinki" border="1">
	<tr>
		<td class="tblShinki">&nbsp;
			<a href="javascript:afjShikiModeComment()">
				コメント新規登録
			</a>&nbsp;		
		</td>
		<td class="tblShinki">&nbsp;
			<a href="javascript:afjShikiModeTopics()">
				トピックス新規登録
			</a>&nbsp;		
		</td>		
	</tr>
</table>
<%
	call asEditCommentHtml
	call asEditTopicsHtml
%>

<input type="hidden" name="hidPhase" value="0">
<input type="hidden" name="hidTopicsFlg" value>
<input type="hidden" name="hidCommentUpdateFlg" value="<%=apintCommentUpdateFlg%>">
<input type="hidden" name="hidTopicsUpdateFlg" value="<%=apintTopicsUpdateFlg%>">
</form>


<script Language="JavaScript">
<!--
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
</body>
</html>

<%
end sub
%>
<%
sub asEditCommentHtml()
'************************************************************************
'*  関数名　　: asEditCommentHtml() 
'*  機能概要　: コメント部画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDisabled
Dim xCommentStartY
Dim xCommentStartM
Dim xCommentStartD
Dim xCommentEndY
Dim xCommentEndM
Dim xCommentEndD
Dim xComment
Dim xCommentDisp

on error resume next

if trim(request("hidTopicsFlg")) ="0" and apintErrorFlg = 0 then
	'登録・更新成功時→クリア
	xComment=""
	xCommentStartY=left(apstrSysDate,4)
	xCommentStartM=mid(apstrSysDate,6,2)
	xCommentStartD=mid(apstrSysDate,9,2)
	xCommentEndY=""
	xCommentEndM=""
	xCommentEndD=""
	xCommentDisp="1"
else
	xComment=request("txtComment")
	if trim(request("selCommentStartYear"))= "" then
		xCommentStartY = left(apstrSysDate,4)
		xCommentStartM = mid(apstrSysDate,6,2)
		xCommentStartD = mid(apstrSysDate,9,2)
	else
		xCommentStartY = request("selCommentStartYear")
		xCommentStartM = request("selCommentStartMonth")
		xCommentStartD = request("selCommentStartDay")
	end if		
	xCommentEndY = request("selCommentEndYear")
	xCommentEndM = request("selCommentEndMonth") 
	xCommentEndD = request("selCommentEndDay") 
	xCommentDisp=trim(request("rdoCommentDisp"))

end if
%>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<a name="comment"></a>
<!--コメント管理-->
<table width="720px">
	<tr height="30px" valign="top">
		<td width="30px" align="right"><img src="../image/indexGreen.gif" WIDTH="16" HEIGHT="16"></td>
		<td class="fontSubTitle">コメント管理</td>
		<td align="right">
			<%if trim(request("rdoCommentAll")) <>"1" then%>
			<input type="radio" name="rdoCommentAll" value="0" onclick="frmContent.action='topics.asp#comment';frmContent.submit();" checked>本日時点
			<input type="radio" name="rdoCommentAll" value="1" onclick="frmContent.action='topics.asp#comment';frmContent.submit();">全データ
			<%else%>
			<input type="radio" name="rdoCommentAll" value="0" onclick="frmContent.action='topics.asp#comment';frmContent.submit();">本日時点
			<input type="radio" name="rdoCommentAll" value="1" onclick="frmContent.action='topics.asp#comment';frmContent.submit();" checked>全データ
			<%end if%>
		</td>
	</tr>	
</table>

<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" class="tblBase">
	<tr align="center">
		<td class="tdHeadGray" width="440px">コメント内容</td>
		<td class="tdHeadGray" width="100px">表示開始日</td>
		<td class="tdHeadGray" width="100px">表示終了日</td>
		<td class="tdHeadGray" width="80px">掲載状況</td>
	</tr>
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<div id="Layer_List" style="position:relative; width:740px; height:103px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow-y:scroll;">
	<table width="720px" class="tblBase">
		<%for xIdx = 0 to apintCommentCnt-1%>
		<tr>
			<td class="tdFieldWhite" width="440px">
				<a href="javascript:asjUpdateModeComment(
							'<%=apstrComment(0,xIdx)%>',
							'<%=replace(replace(apstrComment(1,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=apstrComment(2,xIdx)%>',
							'<%=apstrComment(3,xIdx)%>',
							'<%=apstrComment(4,xIdx)%>');">
					<%=apstrComment(1,xIdx)%>
				</a>
			</td>
			<td class="tdFieldWhite" width="100px" align="center">			
				<%=apstrComment(2,xIdx)%>
			</td>
			<td class="tdFieldWhite" width="100px" align="center">
				<%=apstrComment(3,xIdx)%>
			</td>
			<td class="tdFieldWhite" width="80px" align="center">
				<%=apstrComment(5,xIdx)%>
			</td>
		</tr>		
		<%next%>		
	</table>
</div>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<!--入力部-->
<table width="720px" class="tblBase">
	<input type="hidden" name="hidCommentCd" value="<%=request("hidCommentCd")%>">
	<tr>
		<td class="tdHeadBlue" width="180px">コメント内容</td>
		<td class="tdFieldBlue">
			<textarea name="txtComment" style="width:100%;height:35px" maxlength="100"><%=xComment%></textarea>		
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px">表示開始日</td>
		<td class="tdFieldBlue">
			<select name="selCommentStartYear">
				<%for xIdx = ccur(xCommentStartY)-1 to ccur(xCommentStartY)+1%>
					<%if ccur(xCommentStartY)=xIdx then%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 年&nbsp;		
				<select name="selCommentStartMonth">
				<%for xIdx = 1 to 12%>
					<%if ccur(xCommentStartM)=xIdx then%>
					<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 月&nbsp;		
				<select name="selCommentStartDay">
				<%for xIdx = 1 to 31%>
					<%if ccur(xCommentStartD)=xIdx then%>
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
			<select name="selCommentEndYear">
		<%if trim(xCommentEndY) <>"" then%>
				<option value>
			<%for xIdx = ccur(xCommentEndY)-1 to ccur(xCommentEndY)+1%>
				<%if ccur(xCommentEndY)=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
		<%else%>
				<option value selected>
			<%for xIdx = ccur(xCommentStartY)-1 to ccur(xCommentStartY)+1%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<%next%>
		<%end if%>
			</select> 年&nbsp;		
			<select name="selCommentEndMonth">			
				<option value selected>
			<%for xIdx = 1 to 12%>
				<%if trim(xCommentEndM)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>		
			</select> 月&nbsp;		
			<select name="selCommentEndDay">							
				<option value>
			<%for xIdx = 1 to 31%>
				<%if trim(xCommentEndD)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>	
			</select> 日					
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">表示</td>
		<td class="tdFieldBlue">
			<%if xCommentDisp<>"0" then%>
			<input type="radio" name="rdoCommentDisp" value="1" checked>表示
			<input type="radio" name="rdoCommentDisp" value="0">非表示
			<%else%>
			<input type="radio" name="rdoCommentDisp" value="1">表示
			<input type="radio" name="rdoCommentDisp" value="0" checked>非表示
			<%end if%>
		</td>
	</tr>
</table>	
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px">
<%if trim(apintCommentUpdateFlg) <> "1" then%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" onclick="afResetComment()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgInsert" src="../image/btnInsert.gif" width="100px" height="35px" onclick="afjJikkoComment()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgInsert,'btnInsertOn')" onMouseOut="asjMouseEvent(imgInsert,'btnInsert')">
		</td>
	</tr>
<%else%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" onclick="afResetComment()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgUpdate" src="../image/btnUpdateS.gif" width="100px" height="35px" onclick="afjJikkoComment()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdateS')">
		</td>
	</tr>
<%end if%>	
</table>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<script Language="JavaScript">
<!--
//更新モードへ
function asjUpdateModeComment(vCd,vComment,vStart,vEnd,vDispFlg){
	frmContent.hidCommentCd.value=vCd;
	frmContent.txtComment.value=vComment;
	
	frmContent.selCommentStartYear.value=vStart.substring(0,4);
	frmContent.selCommentStartMonth.value=vStart.substring(5,7);
	frmContent.selCommentStartDay.value=vStart.substring(8,10)	;
	
	if (vEnd=="") {
		frmContent.selCommentEndYear.value='';
		frmContent.selCommentEndMonth.value='';
		frmContent.selCommentEndDay.value='';
	}else{
		frmContent.selCommentEndYear.value=vEnd.substring(0,4);
		frmContent.selCommentEndMonth.value=vEnd.substring(5,7);
		frmContent.selCommentEndDay.value=vEnd.substring(8,10);
	}
	if (vDispFlg=="1") {
		frmContent.rdoCommentDisp[0].checked=true;
	}else{
		frmContent.rdoCommentDisp[1].checked=true;
	}
	frmContent.hidCommentUpdateFlg.value="1";
	frmContent.action ="topics.asp#comment";
	frmContent.submit();
}
//新規モードへ
function afjShikiModeComment(){
	frmContent.hidCommentCd.value='';
	frmContent.hidCommentCd.value='';
	frmContent.txtComment.value='';
	
	frmContent.selCommentStartYear.value='<%=left(apstrSysDate,4)%>'
	frmContent.selCommentStartMonth.value='<%=mid(apstrSysDate,6,2)%>'
	frmContent.selCommentStartDay.value='<%=mid(apstrSysDate,9,2)%>'
	
	frmContent.selCommentEndYear.value='';
	frmContent.selCommentEndMonth.value='';
	frmContent.selCommentEndDay.value='';
	frmContent.rdoCommentDisp[0].checked=true;
	
	frmContent.hidCommentUpdateFlg.value="0";
	frmContent.action ="topics.asp#comment";
	frmContent.submit();
}

//登録・更新 実行
function afjJikkoComment(){

	//入力チェック
	if (csFuncIsBlank(frmContent.txtComment,"コメント内容")==false){return false};
	if (csFuncChkLength(frmContent.txtComment,100)==false){return false};
	
	<% csChkDate "frmContent.selCommentStartYear","frmContent.selCommentStartMonth","frmContent.selCommentStartDay" %>
	if ((frmContent.selCommentEndYear.value=='' && frmContent.selCommentEndMonth.value=='' && frmContent.selCommentEndDay.value=='')==false){
		<% csChkDate "frmContent.selCommentEndYear","frmContent.selCommentEndMonth","frmContent.selCommentEndDay" %>
		<% csDatecompare "frmContent.selCommentStartYear","frmContent.selCommentStartMonth","frmContent.selCommentStartDay","frmContent.selCommentEndYear","frmContent.selCommentEndMonth","frmContent.selCommentEndDay" %>
	}
	frmContent.hidTopicsFlg.value="0";
	frmContent.action ="topics.asp#comment";
	frmContent.submit();
}
//コメント部リセット
function afResetComment(){

	frmContent.txtComment.value='<%=xComment%>'
	frmContent.selCommentStartYear.value='<%=xCommentStartY%>'
	frmContent.selCommentStartMonth.value='<%=xCommentStartM%>'
	frmContent.selCommentStartDay.value='<%=xCommentStartD%>'
	frmContent.selCommentEndYear.value='<%=xCommentEndY%>'
	frmContent.selCommentEndMonth.value='<%=xCommentEndM%>'
	frmContent.selCommentEndDay.value='<%=xCommentEndD%>'
	<% if xCommentDisp<>"0" then%>
	frmContent.rdoCommentDisp[0].checked=true;
	<% else%>
	frmContent.rdoCommentDisp[1].checked=true;
	<% end if%>
}


//-->
</script>
<%end sub%>
<%
sub asEditTopicsHtml()
'************************************************************************
'*  関数名　　: asEditTopicsHtml() 
'*  機能概要　: トピックス部画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDisabled
Dim xTopicsCd
Dim xTopicsDate
Dim xTopicsStart
Dim xTopicsEndY
Dim xTopicsEndM
Dim xTopicsEndD
Dim xTopics
Dim xTopicsDisp

on error resume next

if trim(request("hidTopicsFlg")) ="1" and apintErrorFlg = 0 then
	'登録・更新成功時→クリア
	xTopicsCd = ""
	xTopics=""
	xTopicsDate = left(apstrSysDate,10)
	xTopicsStart=left(apstrSysDate,10)
	'xTopicsEnd=""
	xTopicsEndY=""
	xTopicsEndM=""
	xTopicsEndD=""
	xTopicsDisp="1"
else
	xTopicsCd = request("hidTopicsCd")
	xTopics=request("txtTopics")
	xTopicsDate =  request("selTopicsDateYear") & "/" & request("selTopicsDateMonth") & "/" & request("selTopicsDateDay") 
	if xTopicsDate = "//" then
		xTopicsDate=left(apstrSysDate,10)
	end if
	xTopicsStart = request("selTopicsStartYear") & "/" & request("selTopicsStartMonth") & "/" & request("selTopicsStartDay") 
	if xTopicsStart = "//" then
		xTopicsStart=left(apstrSysDate,10)
	end if
	'xTopicsEnd = request("selTopicsEndYear") & "/" & request("selTopicsEndMonth") & "/" & request("selTopicsEndDay") 
	'if xTopicsEnd = "//" then
	'	xTopicsEnd=""
	'end if
	xTopicsEndY = request("selTopicsEndYear")
	xTopicsEndM = request("selTopicsEndMonth")
	xTopicsEndD = request("selTopicsEndDay")
	xTopicsDisp=trim(request("rdoTopicsDisp"))

end if
%>

<!--トピックス管理-->
<a name="topics"></a>
<table width="720px">
	<tr height="30px" valign="top">
		<td width="30px" align="right"><img src="../image/indexGreen.gif" WIDTH="16" HEIGHT="16"></td>
		<td class="fontSubTitle">トピックス管理</td>
		<td align="right">
			<%if trim(request("rdoTopicsAll")) <>"1" then%>
			<input type="radio" name="rdoTopicsAll" value="0" onclick="frmContent.action='topics.asp#topics';frmContent.submit();" checked>本日時点
			<input type="radio" name="rdoTopicsAll" value="1" onclick="frmContent.action='topics.asp#topics';frmContent.submit();">全データ
			<%else%>
			<input type="radio" name="rdoTopicsAll" value="0" onclick="frmContent.action='topics.asp#topics';frmContent.submit();">本日時点
			<input type="radio" name="rdoTopicsAll" value="1" onclick="frmContent.action='topics.asp#topics';frmContent.submit();" checked>全データ			
			<%end if%>
		</td>
	</tr>	
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" class="tblBase">
	<tr align="center">
		<td class="tdHeadGray" width="100px">日付</td>
		<td class="tdHeadGray" width="340px">コメント内容</td>
		<td class="tdHeadGray" width="100px">表示開始日</td>
		<td class="tdHeadGray" width="100px">表示終了日</td>
		<td class="tdHeadGray" width="80px">掲載状況</td>
	</tr>
</table>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<div id="Layer_List" style="position:relative; width:740px; height:103px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow-y:scroll;">
	<table width="720px" class="tblBase">
		<%for xIdx = 0 to apintTopicsCnt-1%>
		<tr>
			<td class="tdFieldWhite" width="100px" align="center">
				<a href="javascript:asjUpdateModeTopics(
							'<%=apstrTopics(0,xIdx)%>',
							'<%=apstrTopics(1,xIdx)%>',
							'<%=replace(replace(apstrTopics(2,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=apstrTopics(3,xIdx)%>',
							'<%=apstrTopics(4,xIdx)%>',
							'<%=apstrTopics(5,xIdx)%>');">
					<%=apstrTopics(1,xIdx)%>
				</a>
			</td>
			<td class="tdFieldWhite" width="340px">
				<a href="javascript:asjUpdateModeTopics(
							'<%=apstrTopics(0,xIdx)%>',
							'<%=apstrTopics(1,xIdx)%>',
							'<%=replace(replace(apstrTopics(2,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=apstrTopics(3,xIdx)%>',
							'<%=apstrTopics(4,xIdx)%>',
							'<%=apstrTopics(5,xIdx)%>');">
					<%=apstrTopics(2,xIdx)%>
				</a>
			</td>
			<td class="tdFieldWhite" width="100px" align="center">
				<%=apstrTopics(3,xIdx)%>				
			</td>
			<td class="tdFieldWhite" width="100px" align="center">
				<%=apstrTopics(4,xIdx)%>
			</td>
			<td class="tdFieldWhite" width="80px" align="center">
				<%=apstrTopics(6,xIdx)%>
			</td>
		</tr>		
		<%next%>		
	</table>
</div>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>

<!--入力部-->
<table width="720px" class="tblBase">
	<tr>
		<input type="hidden" name="hidTopicsCd" value="<%=xTopicsCd%>">
		<td class="tdHeadBlue" width="180px">日付</td>
		<td class="tdFieldBlue">
			<select name="selTopicsDateYear">
				<%for xIdx = ccur(left(xTopicsDate,4))-1 to ccur(left(xTopicsDate,4))+1%>
					<%if ccur(left(xTopicsDate,4))=xIdx then%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 年&nbsp;		
				<select name="selTopicsDateMonth">
				<%for xIdx = 1 to 12%>
					<%if ccur(mid(xTopicsDate,6,2))=xIdx then%>
					<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 月&nbsp;		
				<select name="selTopicsDateDay">
				<%for xIdx = 1 to 31%>
					<%if ccur(mid(xTopicsDate,9,2))=xIdx then%>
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
		<td class="tdHeadBlue" width="180px">トピックス内容</td>
		<td class="tdFieldBlue">
			<textarea name="txtTopics" style="width:100%;height:35px" maxlength="100"><%=xTopics%></textarea>		
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px">表示開始日</td>
		<td class="tdFieldBlue">
			<select name="selTopicsStartYear">
				<%for xIdx = ccur(left(xTopicsStart,4))-1 to ccur(left(xTopicsStart,4))+1%>
					<%if ccur(left(xTopicsStart,4))=xIdx then%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 年&nbsp;		
				<select name="selTopicsStartMonth">
				<%for xIdx = 1 to 12%>
					<%if ccur(mid(xTopicsStart,6,2))=xIdx then%>
					<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>
				<%next%>
				</select> 月&nbsp;		
				<select name="selTopicsStartDay">
				<%for xIdx = 1 to 31%>
					<%if ccur(mid(xTopicsStart,9,2))=xIdx then%>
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
			<select name="selTopicsEndYear">
		<%if xTopicsEndY ="" then%>
				<option value selected>
			<%for xIdx = ccur(left(xTopicsStart,4))-1 to ccur(left(xTopicsStart,4))+1%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<%next%>			
		<%else%>
				<option value>
			<%for xIdx = ccur(xTopicsEndY)-1 to ccur(xTopicsEndY)+1%>
				<%if ccur(xTopicsEndY)=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
		<%end if%>				
			</select> 年&nbsp;		
			<select name="selTopicsEndMonth">
				<option value selected>
			<%for xIdx = 1 to 12%>
				<%if trim(xTopicsEndM)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 月&nbsp;		
			<select name="selTopicsEndDay">
				<option value>
			<%for xIdx = 1 to 31%>
				<%if trim(xTopicsEndD)=right("0" & xIdx,2) then%>
				<option value="<%=right("0" & xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 日						
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">表示</td>
		<td class="tdFieldBlue">	
			<%if trim(xTopicsDisp)<>"0" then%>
			<input type="radio" name="rdoTopicsDisp" value="1" checked>表示
			<input type="radio" name="rdoTopicsDisp" value="0">非表示		
			<%else%>
			<input type="radio" name="rdoTopicsDisp" value="1">表示
			<input type="radio" name="rdoTopicsDisp" value="0" checked>非表示
			<%end if%>			
		</td>
	</tr>
</table>	
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px">
<%if trim(apintTopicsUpdateFlg) <> "1" then%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgResetT" src="../image/btnReset.gif" width="100px" height="25px" onclick="afResetTopics()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgResetT,'btnResetOn')" onMouseOut="asjMouseEvent(imgResetT,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgInsertT" src="../image/btnInsert.gif" width="100px" height="35px" onclick="afjJikkoTopics()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgInsertT,'btnInsertOn')" onMouseOut="asjMouseEvent(imgInsertT,'btnInsert')">
		</td>
	</tr>
<%else%>
	<tr valign="bottom">
		<td align="right">
			<img id="imgResetT" src="../image/btnReset.gif" width="100px" height="25px" onclick="afResetTopics()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgResetT,'btnResetOn')" onMouseOut="asjMouseEvent(imgResetT,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgUpdateT" src="../image/btnUpdateS.gif" width="100px" height="35px" onclick="afjJikkoTopics()" style="cursor: pointer" onMouseOver="asjMouseEvent(imgUpdateT,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdateT,'btnUpdateS')">
		</td>
	</tr>
<%end if%>	
</table>
<table height="500px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<script Language="JavaScript">
<!--
//更新モードへ
function asjUpdateModeTopics(vCd,vDate,vTopics,vStart,vEnd,vDispFlg){
	frmContent.hidTopicsCd.value=vCd
	frmContent.txtTopics.value=vTopics
	
	frmContent.selTopicsDateYear.value=vDate.substring(0,4)
	frmContent.selTopicsDateMonth.value=vDate.substring(5,7)
	frmContent.selTopicsDateDay.value=vDate.substring(8,10)	

	frmContent.selTopicsStartYear.value=vStart.substring(0,4)
	frmContent.selTopicsStartMonth.value=vStart.substring(5,7)
	frmContent.selTopicsStartDay.value=vStart.substring(8,10)

	if (vEnd=="") {
		frmContent.selTopicsEndYear.value=''
		frmContent.selTopicsEndMonth.value=''
		frmContent.selTopicsEndDay.value=''
	}else{
		frmContent.selTopicsEndYear.value=vEnd.substring(0,4)
		frmContent.selTopicsEndMonth.value=vEnd.substring(5,7)
		frmContent.selTopicsEndDay.value=vEnd.substring(8,10)
	}
	if (vDispFlg=="1") {
		frmContent.rdoTopicsDisp[0].checked=true;
	}else{
		frmContent.rdoTopicsDisp[1].checked=true;
	}
	frmContent.hidTopicsUpdateFlg.value="1"
	frmContent.action ="topics.asp#Topics"
	frmContent.submit()
}
//新規モードへ
function afjShikiModeTopics(){
	frmContent.hidTopicsCd.value=''
	frmContent.hidTopicsCd.value=''
	frmContent.txtTopics.value=''
	
	frmContent.selTopicsDateYear.value=''
	frmContent.selTopicsDateMonth.value=''
	frmContent.selTopicsDateDay.value=''
	
	frmContent.selTopicsStartYear.value='<%=left(apstrSysDate,4)%>'
	frmContent.selTopicsStartMonth.value='<%=mid(apstrSysDate,6,2)%>'
	frmContent.selTopicsStartDay.value='<%=mid(apstrSysDate,9,2)%>'
	
	frmContent.selTopicsEndYear.value=''
	frmContent.selTopicsEndMonth.value=''
	frmContent.selTopicsEndDay.value=''	
	frmContent.rdoTopicsDisp[0].checked=true;
	
	frmContent.hidTopicsUpdateFlg.value="0"
	frmContent.action ="topics.asp#Topics"
	frmContent.submit()
}

//登録・更新 実行
function afjJikkoTopics(){

	//入力チェック
	if (csFuncIsBlank(frmContent.txtTopics,"トピックス内容")==false){return false};
	if (csFuncChkLength(frmContent.txtTopics,100)==false){return false};
	
	<% csChkDate "frmContent.selTopicsDateYear","frmContent.selTopicsDateMonth","frmContent.selTopicsDateDay" %>
	<% csChkDate "frmContent.selTopicsStartYear","frmContent.selTopicsStartMonth","frmContent.selTopicsStartDay" %>
	if ((frmContent.selTopicsEndYear.value=='' && frmContent.selTopicsEndMonth.value=='' && frmContent.selTopicsEndDay.value=='')==false){
		<% csChkDate "frmContent.selTopicsEndYear","frmContent.selTopicsEndMonth","frmContent.selTopicsEndDay" %>
		<% csDatecompare "frmContent.selTopicsStartYear","frmContent.selTopicsStartMonth","frmContent.selTopicsStartDay","frmContent.selTopicsEndYear","frmContent.selTopicsEndMonth","frmContent.selTopicsEndDay" %>
	}
	frmContent.hidTopicsFlg.value="1";
	frmContent.action ="topics.asp#Topics";
	frmContent.submit();
}
//トピックス部
function afResetTopics(){

	frmContent.selTopicsDateYear.value='<%=left(xTopicsDate,4)%>'
	frmContent.selTopicsDateMonth.value='<%=mid(xTopicsDate,6,2)%>'
	frmContent.selTopicsDateDay.value='<%=mid(xTopicsDate,9,2)%>'
	frmContent.txtTopics.value='<%=xTopics%>'
	frmContent.selTopicsStartYear.value='<%=left(xTopicsStart,4)%>'
	frmContent.selTopicsStartMonth.value='<%=mid(xTopicsStart,6,2)%>'
	frmContent.selTopicsStartDay.value='<%=mid(xTopicsStart,9,2)%>'
	frmContent.selTopicsEndYear.value='<%=xTopicsEndY%>'
	frmContent.selTopicsEndMonth.value='<%=xTopicsEndM%>'
	frmContent.selTopicsEndDay.value='<%=xTopicsEndD%>'
	<% if xTopicsDisp<>"0" then%>
	frmContent.rdoTopicsDisp[0].checked=true;
	<% else%>
	frmContent.rdoTopicsDisp[1].checked=true;
	<% end if%>
}
//-->
</script>

<%end sub%>

<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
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