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
'*  ファイル名　  : seminar.asp
'*  版数　　　　　: 001
'*  機能概要　　　: セミナー案内サブウィンドウ
'*  備考　　　　　:
'*  更新履歴　    : 2009/05/11 Rev 9.5.11 新規作成 by 大庭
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
<title>株式会社トーホービジネスサービス：品質管理代行サービス　セミナーのお知らせ</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%


	Dim apstrSeminar()
	Dim apintSeminarCnt
	Dim apstrSysDate
	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	'ｾﾐﾅｰ情報取得
	if afGetSeminar() = false then
		exit sub
	end if
	
	'HTML作成
	call asEditHtml	
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>

<%
function afGetSeminar()
'************************************************************************
'*  関数名　　: afGetSeminar() 
'*  機能概要　: ｾﾐﾅｰ情報取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xTemp() 
Dim xCnt

	afGetSeminar = false
	
	apstrSysDate = cfSetDateTime()
	
	'セミナー表示件数取得	
	xSql = "select ｾﾐﾅｰ案内表示件数 from M_品質管理"
	xSql = xSql & " where REC_KEY=1"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetSeminar(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE	
	case SQL_SUCCESS
	end select		
	
	'セミナー取得
	xSql = "select TOP " & xTemp(0,0) & " 管理CD,ｺﾒﾝﾄ,ﾌｧｲﾙ名,表示資料名 from BZ_品質管理ｾﾐﾅｰ案内"
	xSql = xSql & " where 表示開始日<='" & left(apstrSysDate,10) & "'"
	xSql = xSql & "   and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='') "
	xSql = xSql & "   and 表示ﾌﾗｸﾞ=1"
	xSql = xSql & " order by 表示開始日"
			
	Select Case cfMkArraySearchData(xSql,apintSeminarCnt,apstrSeminar,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetSeminar(seminar.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE	
	case SQL_SUCCESS
	end select	
	
	afGetSeminar = true

end function
%>

<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成 by 大庭
'************************************************************************
Dim xIdx
%>
<body leftmargin="30px">

<%if apintSeminarCnt>0 then%>
	<table height="50px" width="740px">
	<tr>
		<td width="20px"><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">セミナーのお知らせ</td>
		<td align="right">
			<input type="button" name="btnClose" onclick="window.close()" value="　閉じる　">
		</td>
	</tr>
	</table>
	<table>
		<tr class="fontComment" ><td colspan="3">
			セミナー参加、資料請求、詳細な説明などに関するお問合せは、</td></tr>
		</tr>		
		<tr class="fontComment" valign="middle">
			<td>株式会社トーホービジネスサービス　<%=GCON_TELINQUIRY_SECTION%>　</td>
			<td><img src="../image/iconTel.gif" WIDTH="20" HEIGHT="20"></td>
			<td><%=GCON_TELINQUIRY_NO%>　まで、ご連絡ください。</td>
		</tr>
	</table>		
	<table  class="fontComment" width="740px">
		<tr NOWRAP>
			<td align="left" colspan="3" NOWRAP><hr width="740px" color="darkgray" style="border-style : dotted;"></td>
		</tr>	
	</table>	
	<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
	<table height="10px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
	<table width="720px" >
		<%for xIdx=0 to apintSeminarCnt -1 %>
		<tr height="30px" valign="top">
			<td width="20px" style="padding: 2px 2px 20px 2px"><img src="../image/indexGreen.gif" WIDTH="16" HEIGHT="16"></td>
			<td width="500px"style="padding: 2px 2px 20px 2px">
				<%=replace(apstrSeminar(1,xIdx),vbcrlf,"<br>")%>
			</td>
			<td width="200px" align="right" style="padding: 2px 2px 20px 2px">
				<%if trim(apstrSeminar(2,xIdx)) <>"" then%>
				<a href="javascript:afjSeminarPopUp<%=xIdx%>('<%=left(apstrSeminar(2,xIdx),len(apstrSeminar(2,xIdx))-4)%>','<%=UCase(right(apstrSeminar(2,xIdx),3))%>',<%=apstrSeminar(0,xIdx)%>);">
					<%=apstrSeminar(3,xIdx)%>
				</a>
				<%end if %>
			</td>
		</tr>
		
		<script Language="JavaScript">
		<!--
		var subWinSeminar<%=xIdx%>;
		//セミナーﾎﾟｯﾌﾟｱｯﾌﾟ
		function afjSeminarPopUp<%=xIdx%>(vNm,vType,vCd){
			
			frmDetail.hidNm.value=vNm;
			frmDetail.hidType.value=vType;
			frmDetail.hidSyoCd.value=vCd;		

			if (vType=='PDF' || vType=='JPG' || vType=='GIF'){
				//画像系ﾎﾟｯﾌﾟｱｯﾌﾟ
				asjCloseWindow<%=xIdx%>();	
				var option
				option = 'width=850,status=0,resizable=1';
				option = option + ',toolbar=0,scrollbars=1';
				option = option + ',location=0,menubar=0,directories=0';

				subWinSeminar<%=xIdx%> = window.open('','subWinSeminar<%=xIdx%>',option);
				frmDetail.target="subWinSeminar<%=xIdx%>"
			}else{
				//画像以外ダウンロード
				frmDetail.target="_self"
			}
			frmDetail.submit();
		}
		//サブウィンドウクローズ
		function asjCloseWindow<%=xIdx%>(){
			if (subWinSeminar<%=xIdx%>!=null) {
				if (!subWinSeminar<%=xIdx%>.closed) {
					subWinSeminar<%=xIdx%>.close();
				}
				subWinSeminar<%=xIdx%> = null;
			}	
		}
		//-->
		</script>
		<%next %>
	</table>

<%end if %>

</body>
<form action="detail.asp" method="POST" name="frmDetail" target="subWin" onsubmit="return false">
	<input type="hidden" name="hidDaiCd" value="99999">
	<input type="hidden" name="hidChuCd" value="0">
	<input type="hidden" name="hidSyoCd" value>
	<input type="hidden" name="hidNm" value>	
	<input type="hidden" name="hidType" value>
</form>

</html>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/05/11 Rev 9.5.11 新規作成 by 大庭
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