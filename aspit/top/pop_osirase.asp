<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 11.8.9 pop_osirase.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop_osirase.asp
'*  機能概要    : お知らせをポップアップ表示する
'*  備考        : 
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.1.26  divによるｽｸﾛｰﾙ制御を削除 by 神田
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'*              : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末%>
<meta name="viewport" content="width=700px;">
<%End If%>
<title>ASPITからのお知らせ</title>
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<%
Dim apPhase

CONST CON_BackColor="#FFFFC8"
CONST CON_FieldColor="#FFFFA4"
CONST CON_TitleColor="#F97C00"

Dim apOsiraseData()
Dim apOsiraseCnt
' -- add sta Rev 11.5.18 by y.ikematsu
Dim apKinkyuFlg   '緊急連絡先登録ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ
Dim apDispOsiFlg  'お知らせ表示有無ﾌﾗｸﾞ
' -- add end Rev 11.5.18 by y.ikematsu
    
    call asMain

sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************

	'セッションチェック
''	if not cfSessionChk then exit sub
	If Not cfPortalSessionChk() Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		Call asDisplayMsg(99)
		exit sub
	end If
	
' -- add sta Rev 11.5.18 by y.ikematsu
	'ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ、お知らせ表示有無判定
	apKinkyuFlg = Cstr(trim(request("hidKinkyuFlg")))
	
	'お知らせ表示有無判定
	if Cstr(trim(request("hidOsiraseNo"))) = "" then
		apDispOsiFlg = "0"
	else 
		apDispOsiFlg = "1"
	end if
' -- add end Rev 11.5.18 by y.ikematsu
	apPhase = trim(request("hidPhase"))

	if apPhase <> "1" then
	
		'お知らせ情報を取得する
		if afGetOsiraseData() = false then
			exit sub			
		end if
	
	
		'初期画面表示		
		call asEditHtml()
	else
	
		'M_お知らせ表示済みユーザにデータ作成
		if afMakeHyojiZumiData() = false then
			exit sub			
		end if
	end if
	
end sub

function afGetOsiraseData()
'************************************************************************
'*  関数名      : Function afGetOsiraseData()
'*  機能概要    : お知らせ情報を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'************************************************************************
Dim xSql
Dim xOsirase
Dim xIdx
	
	afGetOsiraseData = false 
	
' -- upd sta Rev 11.5.18 by y.ikematsu
	'if trim(request("hidOsiraseNo")) = "" then
	'	Call asDisplayMsg(1)
	'	exit function
	'end if
	
	'緊急連絡先表示ﾌﾗｸﾞが0かつお知らせ情報対象がない場合はｴﾗｰ
	if apKinkyuFlg = "0" and apDispOsiFlg = "0" then
		Call asDisplayMsg(1)
		exit function
	end if
	
	'緊急連絡先表示ﾌﾗｸﾞ1かつお知らせNoが空の場合(=緊急連絡先の表示のみ)、
	'お知らせ情報の取得処理を行わない
	if apKinkyuFlg = "1" and apDispOsiFlg = "0" then
		afGetOsiraseData = true
		exit function
	end if
' -- upd end Rev 11.5.18 by y.ikematsu
	
	xOsirase = split(request("hidOsiraseNo") ,", ")
		
	xSql = "SELECT 投稿番号,投稿者名称,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,isnull(ﾌｧｲﾙ名1K,'') FROM MP_お知らせ "
	xSql = xSql & "WHERE 投稿番号 in (" 
	for xIdx = 0 to ubound(xOsirase)
		if xIdx <> ubound(xOsirase) then
			xSql = xSql & "'" & xOsirase(xIdx) & "',"
		else			
			xSql = xSql & "'" & xOsirase(xIdx) & "')"
		end if
	next 
	xSql = xSql & " order by 掲載開始日 desc,更新日付 desc"
	
	select case  cfMkArraySearchData(xSql,apOsiraseCnt,apOsiraseData,false)
	case SQL_NG		   '異常終了
		call csOutputLogTxt(err.number, "afCheckUsingLogonHistory(category.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
		Call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE 'データ無し		
		Call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select	
	
	afGetOsiraseData = true

end function

sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  機能概要    : 画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'************************************************************************
Dim xIdx
Dim xTypeFlg
Dim xIdxS
%>

<script language="JavaScript">
<!--
var subWinDownLoad;
//詳細画面ﾎﾟｯﾌﾟｱｯﾌﾟ
function afjDownLoad(vNo,vTypeFlg,vType){
	
	frmDownLoad.hidTokoNo.value=vNo;
	frmDownLoad.hidTypeFlg.value=vTypeFlg;		
	frmDownLoad.hidType.value=vType;

	if (vTypeFlg!=0){
		//画像系→ﾎﾟｯﾌﾟｱｯﾌﾟ
		asjSubWinClose();	
		var option
		option = 'width=850,status=0,resizable=1';
		option = option + ',toolbar=0,scrollbars=1';
		option = option + ',location=0,menubar=0,directories=0';

		subWinDownLoad = window.open('','subWinDownLoad',option);
		frmDownLoad.target="subWinDownLoad"
	}else{
		//画像以外→ダウンロード
		frmDownLoad.target="_self"
	}
	frmDownLoad.submit();
}


function asjSubWinClose()
{
	if (subWinDownLoad!=null){
		subWinDownLoad.close();
	}
}
//-->
</script>


<body bgcolor="<%=CON_BackColor%>">
<form name="frmPopOsirase" action="pop_osirase.asp" method="post" target="_self" onsubmit="return false">

<table width="600px" align="center">
<%' -- upd sta Rev 11.5.18 by y.ikematsu
  'お知らせ情報がある場合のみ、以下を表示する %>
<% if apDispOsiFlg = "1" then %>
	<tr><td><font color="red"><b>ASPITからの重要なお知らせです。内容をご確認ください。</b></font></td></tr>
	<tr><td align="right"><b><%=apOsiraseCnt%>件</b></td></tr>
<%  end if %>
	
<%' -- add sta Rev 11.5.18 by y.ikematsu %>
<%  if apKinkyuFlg= "1" then %>
		<tr><td align="center"><font color="red"><b>----------------------------------------------------------</b></font></td></tr>
		<tr><td align="center"><font color="red"><b>&nbsp;</b></font></td></tr>
		<tr><td align="center"><font color="red"><b>「会員様個人情報」より、緊急連絡先の登録を行ってください。</b></font></td></tr>
		<tr><td align="center"><font color="red"><b>&nbsp;</b></font></td></tr>
		<tr><td align="center"><font color="red"><b>----------------------------------------------------------</b></font></td></tr>
		<tr><td>&nbsp;</td></tr>
<%  end if %>
<%' -- add end Rev 11.5.18 by y.ikematsu%>

</table>
<%' -- upd sta Rev 11.5.18 by y.ikematsu
  'お知らせ情報がある場合のみ、以下を表示する %>
<% if apDispOsiFlg = "1" then %>
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<!-- ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝの場合はdiv制御を行わない -->
	<div id="Layer_List" style="position:relative; width:100%; height:300px; z-index:1; left: 0px; top: 0px;overflow-y:auto;padding-left:5px">
	<%End If%>
	<%for xIdx = 0 to ubound(apOsiraseData,2)%>
		<table width="600px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="3">
			<tr>
				<td bgcolor="<%=CON_TitleColor%>" width="80px" nowrap>
					<font color="white"><b>タイトル</b></font>
				</td>
				<td bgcolor="<%=CON_FieldColor%>">
					<% = replace(apOsiraseData(2,xIdx),chr(13),"<br>") %>&nbsp;
				</td>
			</tr>
			<tr>
				<td bgcolor="<%=CON_TitleColor%>" width="80px" nowrap>
					<font color="white"><b>概要</b></font>
				</td>
				<td bgcolor="<%=CON_FieldColor%>">
					<% = replace(apOsiraseData(3,xIdx),chr(13),"<br>") %>&nbsp;
				</td>
			</tr>
			<tr>
				<td bgcolor="<%=CON_TitleColor%>" width="80px" nowrap>
					<font color="white"><b>内容</b></font>
				</td>
				<td bgcolor="<%=CON_FieldColor%>">
					<% = replace(apOsiraseData(4,xIdx),chr(13),"<br>") %>&nbsp;
				</td>
			</tr>
			<tr>
				<td bgcolor="<%=CON_TitleColor%>" width="80px" nowrap>
					<font color="white"><b>添付</b></font>
				</td>
				<td bgcolor="<%=CON_FieldColor%>">
					<% if trim(apOsiraseData(5,xIdx))="" then %>
						&nbsp;
					<%else
						xTypeFlg=0
						for xIdxS = 0 to ubound(agarrPouUpFileExtentionsImage)
							if UCase(right(trim(apOsiraseData(5,xIdx)),3)) = agarrPouUpFileExtentionsImage(xIdxS) then
								xTypeFlg=1  '画像系→ブラウザ上で表示　それ以外、ダウンロード
								exit for
							end if
						next
						for xIdxS = 0 to ubound(agarrPouUpFileExtentionsPdf)
							if UCase(right(trim(apOsiraseData(5,xIdx)),3)) = agarrPouUpFileExtentionsPdf(xIdxS) then
								xTypeFlg=2  'PDF→ブラウザ上で表示　それ以外、ダウンロード
								exit for
							end if
						next 					 
					%>
						<a href="javascript:afjDownLoad('<%=apOsiraseData(0,xIdx)%>',<%=xTypeFlg%>,'<%=UCase(right(trim(apOsiraseData(5,xIdx)),3))%>');">				
							<%= trim(apOsiraseData(5,xIdx))%>&nbsp;
						</a>
					<%end if%>
				</td>
			</tr>
		</td></tr></table>
		<br>
<%		next%>
<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<!-- ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝの場合はdiv制御を行わない -->
		</div>
<%	End If%>
<% end if %>
<%' -- upd end Rev 11.5.18 by y.ikematsu %>

<%' -- upd sta Rev 11.5.18 by y.ikematsu
  'お知らせ情報がある場合のみ、以下を表示する(内容確認ﾁｪｯｸﾎﾞｯｸｽ) %>
<% if apDispOsiFlg = "1" then %>
	<table width="600px" ALIGN="center" height="50px">

	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝの時は大きく表示%>
		<tr><td align="left" width="10%">	
			<%if trim(SESSION("Admin_ComType"))="1" then %>
			<input type="checkbox" name="chkKakunin" value="1" style="width:30px;height:30px;" disabled>
			<%else%>
			<input type="checkbox" name="chkKakunin" value="1" style="width:30px;height:30px;">
			<%end if%>
		</td>
		<td align="left" width="60%">
			<font style="font-size:12pt;">内容確認<br>(次回以降、このメッセージを表示しない)</font>
		</td>
		<td align="right" valign="middle">
			<img src="../Image/button/close.gif" ALT="閉じる" name="btnClose" style="cursor: pointer"
			 onclick="if(document.frmPopOsirase.chkKakunin.checked==true){frmPopOsirase.submit()}else{window.close();};" WIDTH="135px" HEIGHT="40px">
			</td></tr>
	<%Else%>
		<tr><td width="70%">
			<%if trim(SESSION("Admin_ComType"))="1" then %>
			<input type="checkbox" name="chkKakunin" value="1" disabled>
			<%else%>
			<input type="checkbox" name="chkKakunin" value="1">
			<%end if%>
			内容確認（次回以降、このメッセージを表示しない）
		</td>
		<td align="right">	
			<img src="../Image/button/close.gif" ALT="閉じる" name="btnClose" style="cursor: pointer"
			 onclick="if(chkKakunin.checked==true){frmPopOsirase.submit()}else{top.window.close();};" WIDTH="85" HEIGHT="27">	
		</td></tr>
	<%End If%>
	</table>
<% else %>
	<% '緊急連絡先ﾒｯｾｰｼﾞのみの場合、「内容確認」ﾁｪｯｸﾎﾞｯｸｽを表示しない %>
	<table width="600px" ALIGN="center" height="50px">
	  <tr>

		<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝの時は大きく表示%>
			<td align="right" valign="middle">
			  <img src="../Image/button/close.gif" ALT="閉じる" name="btnClose" style="cursor: pointer"
			       onclick="top.window.close();" WIDTH="135px" HEIGHT="40px"></td>
		<%Else%>
			<td align="right">	
			  <img src="../Image/button/close.gif" ALT="閉じる" name="btnClose" style="cursor: pointer"
			       onclick="top.window.close();" WIDTH="85" HEIGHT="27">	
			</td>
		<%End If%>
	  </tr>
	</table>
<% end if %>
<%' -- upd end Rev 11.5.18 by y.ikematsu %>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidOsiraseNo" value="<%=request("hidOsiraseNo")%>">
</form>
<form name="frmDownLoad" action="fileDownLoad.asp" method="post" target onsubmit="return false">
	<input type="hidden" name="hidTableKbn" value="1">
	<input type="hidden" name="hidTokoNo" >
	<input type="hidden" name="hidTypeFlg">
	<input type="hidden" name="hidType">
</form>
</body>
</html>
<%
end sub


function afMakeHyojiZumiData()
'************************************************************************
'*  関数名      : Function afMakeHyojiZumiData()
'*  機能概要    : M_お知らせ表示済ユーザにデータ作成
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭 
'************************************************************************
Dim xSql
Dim xSysDate
Dim xCnt
Dim xOsirase
Dim xIdx

on error resume next		

afMakeHyojiZumiData = false 

	objConn.BeginTrans

	xOsirase = split(request("hidOsiraseNo"),", ")
	
	xSysDate = cfSetDatetime

	for xIdx =0 to ubound(xOsirase)
	
		xSql = "DELETE FROM M_お知らせ表示済ﾕｰｻﾞ "
		xSql = xSql & "WHERE 投稿番号 ='" & xOsirase(xIdx) & "' "
		xSql = xSql & " AND 企業CD=" & Session("ComCd")
		xSql = xSql & " AND 店舗CD=" & Session("BrcCd")
		xSql = xSql & " AND ﾕｰｻﾞID='" &  trim(Session("LogonID")) & "'"

		objConn.execute xSql,xCnt
	
		if ERR.NUMBER = 0 then
		else
			'ｴﾗｰﾛｸﾞ
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afMakeHyojiZumiData(pop_osirase.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
			call asDisplayMsg(99)
			exit function
		end if


		xSql = "INSERT INTO M_お知らせ表示済ﾕｰｻﾞ ("
		xSql = xSql & "投稿番号,企業CD,店舗CD,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "'" & xOsirase(xIdx) & "'," & Session("ComCd") & "," & Session("BrcCd")
		xSql = xSql & ",'" &  trim(Session("LogonID")) & "','" & xSysDate & "')" 
	
		objConn.execute xSql,xCnt
	
		if ERR.NUMBER = 0 then
		else
			'ｴﾗｰﾛｸﾞ
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afMakeHyojiZumiData(pop_osirase.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
			call asDisplayMsg(99)
			exit function
		end if	
	
	next

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	
	'データベース接続解除
	call cfCloseDatabase
	
	
	'画面を閉じる
%>	
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	</head>
	<body onload="top.window.close()">
	</body>

<%
	afMakeHyojiZumiData = true

end function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asDisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数        : ByVal apintMsgCd : ﾒｯｾｰｼﾞCD(IN)
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 1
		apstrMsg = "表示するデータがありませんでした"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor="<%=CON_BackColor%>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="70%" width="100%">
	<tr align="center" height="50%" valign="bottom">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
		<tr align="center">
		<td NOWRAP align="center">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:100px;">	
		</td>
	</tr>
	</table>
<form name="frmBack" action="pop_pwhenkou.asp" method="post" target="_self">	
	<input type="hidden" name="hidPhase">
</form>	
</body>
	
</html>
<% 
End sub
%>
