<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: パートナー支払情報マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/14 Ver 001 版数を001とする  by 片平
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	
	Dim agstrButtonNM			'フォームボタン名(value)

	Dim agvalTblData()			'検索結果データ
	Dim agvalTblCnt				'検索結果データ	

	Dim aglngGinkouNm	
	Dim aglngGinkouSitenNm	
	
	
	'メイン
	call asMain
	
Sub asMain()

	Dim apintPhase	'ﾌｪｰｽﾞ
	Dim apstrMsg	'ﾒｯｾｰｼﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	call afGetWkInfo	

	select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not afKoushinChk then exit sub
		apintPhase = 7
		apstrMsg = "以下の内容を削除しますか？"
		agstrButtonNM = "削除"	
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		apintPhase = 8
		apstrMsg = "以下の内容で登録しますか？"
		agstrButtonNM = "登録"	
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		apintPhase = 9
		apstrMsg = "以下の内容で更新しますか？"
		agstrButtonNM = "更新"
	case else

	End select
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p><center><strong><font color="red" size="4"><%=apstrMsg%></font></strong></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
			<input type="hidden" name="hidDateTime" value="<%=Request("hidDateTime")%>">			
<%	
	call asEditHTML

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by 片平
'************************************************************************
	Dim apstrTemp



	Dim apstrKeiyakuymd_start
	Dim apstrKeiyakuymd_end
	Dim apstrStopymd
	Dim apstrYoteiday

	
	
	apstrKeiyakuymd_start = Request("txtKeiyakuFY") & "年" & Request("txtKeiyakuFM") & "月" & Request("txtKeiyakuFD") & "日"
	apstrKeiyakuymd_end = Request("txtKeiyakuTY") & "年" & Request("txtKeiyakuTM") & "月" & Request("txtKeiyakuTD") & "日"
	if apstrKeiyakuymd_end = "年0月0日" then
		apstrKeiyakuymd_end = ""
	end if
	apstrStopymd = Request("txtStopDtY") & "年" & Request("txtStopDtM") & "月" & Request("txtStopDtD") & "日"
	if apstrStopymd = "年0月0日" then
		apstrStopymd = ""
	end if
	
	apstrYoteiday = Request("selSeiYoteibi")  & "日"
	if apstrYoteiday = "99日" then
		apstrYoteiday = "月末"
	end if
	
	' 銀行関係の情報を取得
	Call afGetGinkou()	
	
	'HTML作成
	%>

	<table width="495px" align="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>" colspan="2" align="center"><font color="white">パートナー情報</font></td></tr>
	<tr height="27px">
	    <td width="180px" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">パートナーコード</font></td>
	    <td nowrap width="315px" bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoCd") %></label>
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">パートナー名称</font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoNm") %></label>
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white"><FONT color=white>契約開始日</FONT></font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = apstrKeiyakuymd_start %></label>
			<input type="hidden" name="txtKeiyakuFY" value="<% = Request("txtKeiyakuFY") %>">
			<input type="hidden" name="txtKeiyakuFM" value="<% = Request("txtKeiyakuFM") %>">			
			<input type="hidden" name="txtKeiyakuFD" value="<% = Request("txtKeiyakuFD") %>">			
		</td>
	</tr>			
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white"><FONT color=white>契約終了日</FONT></font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = apstrKeiyakuymd_end %></label>
			<input type="hidden" name="txtKeiyakuTY" value="<% = Request("txtKeiyakuTY") %>">
			<input type="hidden" name="txtKeiyakuTM" value="<% = Request("txtKeiyakuTM") %>">
			<input type="hidden" name="txtKeiyakuTD" value="<% = Request("txtKeiyakuTD") %>">		
			<input type="hidden" name="txtKeiyakuT" value="<% = Request("txtKeiyakuT") %>">						
		</td>
	</tr>				
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white"><FONT color=white>停止区分</FONT></font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label>
			<% if Request("selStopKbn") = 0 then %>
				稼動中	
			<% else %>
				停止
			<% end if %>
	    </label>
			<input type="hidden" name="selStopKbn" value="<% = Request("selStopKbn") %>"></td></tr>				
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white"><FONT color=white>停止日付</FONT></font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = apstrStopymd %></label>
			<input type="hidden" name="txtStopDtY" value="<% = Request("txtStopDtY") %>">
			<input type="hidden" name="txtStopDtM" value="<% = Request("txtStopDtM") %>">
			<input type="hidden" name="txtStopDtD" value="<% = Request("txtStopDtD") %>">	
			<input type="hidden" name="txtStopDt" value="<% = Request("txtStopDt") %>">					
		</td>
	</tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">支払予定月</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;
			<label>
<%				select case Request("selSeiYoteigetu")
				case "0"		%>
					翌月
<%				case "1"		%>
					翌々月
<%				case "2"		%>
					翌々々月
<%				end select	%>			
			</label>
			<input type="hidden" name="selSeiYoteigetu" value="<% = Request("selSeiYoteigetu") %>">
		</td>
	</tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">支払予定日</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;
			<label><% = apstrYoteiday %></label>
			<input type="hidden" name="selSeiYoteibi" value="<% = Request("selSeiYoteibi") %>">
		</td>
	</tr>	
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">取引銀行</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = aglngGinkouNm %></label>
			<input type="hidden" name="selHikiotoshiGinkou" value="<% = Request("selHikiotoshiGinkou") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">取引銀行支店</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = aglngGinkouSitenNm %></label>
			<input type="hidden" name="hidShitenCd" value="<% = Request("hidShitenCd") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">預金種別</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label>
<%		select case Request("selYokinSyubetu")
		case "0"		%>
			普通
<%		case "1"		%>
			当座
<%		case "9"		%>
			選択なし
<%		end select	%>		
		</label>
			<input type="hidden" name="selYokinSyubetu" value="<% = Request("selYokinSyubetu") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">口座番号</font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKouzaBangou") %></label>
			<input type="hidden" name="txtKouzaBangou" value="<% = Request("txtKouzaBangou") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">口座名</font></td>
	    <td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKouzaMeigi") %></label>
			<input type="hidden" name="txtKouzaMeigi" value="<% = Request("txtKouzaMeigi") %>"></td></tr>
	<tr height="">&nbsp;</tr>
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>" colspan="2" align="center"><font color="white">宛名情報</font></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">書名</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtSyamei") %></label>
			<input type="hidden" name="txtSyamei" value="<% = Request("txtSyamei") %>"></td></tr>				
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">住所１</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">住所２</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">部署</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtBusyo") %></label>
			<input type="hidden" name="txtBusyo" value="<% = Request("txtBusyo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>"></td></tr>			
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">役職(敬称)</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtYakusyoku") %></label>
			<input type="hidden" name="txtYakusyoku" value="<% = Request("txtYakusyoku") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">備考</font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = Request("txtBikou") %></label>
			<input type="hidden" name="txtBikou" value="<% = Request("txtBikou") %>"></td></tr>			
						
	<tr height="">&nbsp;</tr>
<%
	dim agintI
	dim agstrKbnmeisho

	agintI=0	'初期化
	
	if agvalTblCnt > 0 then
%>	
	<tr height="27px">
	    <td bgcolor="<% = GD_TABLE_TITLE %>" colspan="2" align="center"><font color="white">明細情報</font></td></tr>
<%	
		Do until agintI = agvalTblCnt	
		
			
%>	

	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">区分<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label>
<%		select case agvalTblData(1,agintI)
		case "2"		%>
			仕入先
<%		case "3"		%>
			企業
<%		case "6"		%>
			メーカー
<%		end select	%>			
		</label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">ｺｰﾄﾞ<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(2,agintI) %></label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">名称<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(12,agintI) %></label></td></tr>	
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">課金区分<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(15,agintI) %></label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">関連企業ｺｰﾄﾞ<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(16,agintI) %></label></td></tr>		
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">支払区分<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(13,agintI) %></label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">固定金額<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(8,agintI) %></label></td></tr>						
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">料率<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = FormatNumber( agvalTblData(9,agintI),2,-1,0,-1) %></label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">項目<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(6,agintI) %></label></td></tr>
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">優先順位<% = agintI + 1 %></font></td>
<%
		if  agvalTblData(7,agintI) = "9999" then
%>					
					<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label>&nbsp;</label></td></tr>	
<%
		else
%>	
					<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(7,agintI) %></label></td></tr>	
					
<%
		end if
%>			
		
	<tr height="27px">
		<td bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">明細表示<% = agintI + 1 %></font></td>
		<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">&nbsp;<label><% = agvalTblData(14,agintI) %></label></td></tr>							
<%
			agintI=agintI+1
		loop
	end if
%>	

  
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<td align="center">
			<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
<%		If Request("hidPhase") ="8" Then %>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2" onclick="frmKoushin.hidPhase.value=10;frmKoushin.submit();"></td>
<%		Else %>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2" onclick="frmKoushin.hidPhase.value=11;frmKoushin.submit();"></td>
<%		End If %>			

	</table>
	</form></td></tr>
	</table>
</body>
</html>
<%
End sub
%>



<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by 片平
'************************************************************************

	afKoushinChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr = "select パートナーCD from D_パートナー支払情報 where パートナーCD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>パートナーCD「<% = Request("txtKigyoCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	afKoushinChk = true

end function
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名      : Sub afTourokuChk()
'*  版数        : 001
'*  機能概要    : データ登録時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim strErrMsg
	
	afTourokuChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	'データ重複チェック
	xStr ="select パートナーCD from D_パートナー支払情報 where パートナーCD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		strErrMsg = "パートナーコード「" & objRS("パートナーCD") & "」はすでに登録済みです"	
	else
		if Request("txtKigyoCd") = "0" then
			strErrMsg = "パートナーコードは「0」以外を設定してください。"
		else
			afTourokuChk = true
		end if

	end if
	
	if afTourokuChk = false then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong><% = strErrMsg %></strong></font>
		<p>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="10">
			<input type="hidden" name="hidDateTime" value="<%=Request("hidDateTime")%>">
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>">
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>">
			<input type="hidden" name="txtKeiyakuFY" value="<% = Request("txtKeiyakuFY") %>">
			<input type="hidden" name="txtKeiyakuFM" value="<% = Request("txtKeiyakuFM") %>">			
			<input type="hidden" name="txtKeiyakuFD" value="<% = Request("txtKeiyakuFD") %>">	
			<input type="hidden" name="txtKeiyakuTY" value="<% = Request("txtKeiyakuTY") %>">
			<input type="hidden" name="txtKeiyakuTM" value="<% = Request("txtKeiyakuTM") %>">
			<input type="hidden" name="txtKeiyakuTD" value="<% = Request("txtKeiyakuTD") %>">		
			<input type="hidden" name="txtKeiyakuT" value="<% = Request("txtKeiyakuT") %>">	
			<input type="hidden" name="selStopKbn" value="<% = Request("selStopKbn") %>">
			<input type="hidden" name="txtStopDtY" value="<% = Request("txtStopDtY") %>">
			<input type="hidden" name="txtStopDtM" value="<% = Request("txtStopDtM") %>">
			<input type="hidden" name="txtStopDtD" value="<% = Request("txtStopDtD") %>">	
			<input type="hidden" name="txtStopDt" value="<% = Request("txtStopDt") %>">	
			<input type="hidden" name="selSeiYoteigetu" value="<% = Request("selSeiYoteigetu") %>">
			<input type="hidden" name="selSeiYoteibi" value="<% = Request("selSeiYoteibi") %>">
			<input type="hidden" name="selHikiotoshiGinkou" value="<% = Request("selHikiotoshiGinkou") %>">
			<input type="hidden" name="hidShitenCd" value="<% = Request("hidShitenCd") %>">
			<input type="hidden" name="selYokinSyubetu" value="<% = Request("selYokinSyubetu") %>">
			<input type="hidden" name="txtKouzaBangou" value="<% = Request("txtKouzaBangou") %>">
			<input type="hidden" name="txtKouzaMeigi" value="<% = Request("txtKouzaMeigi") %>">
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
			<input type="hidden" name="txtSyamei" value="<% = Request("txtSyamei") %>">
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
			<input type="hidden" name="txtBusyo" value="<% = Request("txtBusyo") %>">
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
			<input type="hidden" name="txtYakusyoku" value="<% = Request("txtYakusyoku") %>">
			<input type="hidden" name="txtBikou" value="<% = Request("txtBikou") %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2" onclick="frmKoushin.hidPhase.value=10;frmKoushin.submit();">
		</form>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	end if
	
	call cfCloseDatabase

end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by 片平
'************************************************************************

	'HTML作成
%>
<body>
	<center>
	<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
	</center>
</body>
</html>
<%
end sub
%>

<%
function afGetWkInfo()
'************************************************************************
'*  関数名　　: afGetWkInfo()
'*  版数　　　: 001
'*  機能概要　: WD_パートナー支払明細作成よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim xStr

	afGetWkInfo=false

	xStr = xStr & "ORDER BY WD_パートナー支払明細.優先順位,WD_パートナー支払明細.行番号"

	xStr = " SELECT"
	xStr = xStr & " WD_パートナー支払明細.パートナーCD"
	xStr = xStr & ",WD_パートナー支払明細.企業区分"	
	xStr = xStr & ",WD_パートナー支払明細.企業CD"
	xStr = xStr & ",WD_パートナー支払明細.行番号"
	xStr = xStr & ",WD_パートナー支払明細.設定区分"
	xStr = xStr & ",WD_パートナー支払明細.店舗CD"
	xStr = xStr & ",WD_パートナー支払明細.項目名"
	xStr = xStr & ",WD_パートナー支払明細.優先順位"
	xStr = xStr & ",WD_パートナー支払明細.固定額"
	xStr = xStr & ",WD_パートナー支払明細.利率"
	xStr = xStr & ",WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"	
	xStr = xStr & ",WD_パートナー支払明細.備考"		
'	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.企業区分 = '3' THEN M_企業.企業名称 WHEN WD_パートナー支払明細.企業区分 = '2' THEN M_仕入先.仕入先名称 WHEN WD_パートナー支払明細.企業区分 = '6' THEN M_メーカー.メーカー名称 END"			
	xStr = xStr & ",CASE WHEN Isnull(D_請求.社名,'')='' THEN (CASE WHEN WD_パートナー支払明細.企業区分 = '3' THEN (CASE WHEN M_店舗.店舗名称 <> '' then M_企業.企業名称 + '【' + M_店舗.店舗名称 + '】' ELSE M_企業.企業名称 END) WHEN WD_パートナー支払明細.企業区分 = '2' THEN (CASE WHEN M_仕入先営業所.営業所名称 <> '' then M_仕入先.仕入先名称 + '【' + M_仕入先営業所.営業所名称 + '】' ELSE M_仕入先.仕入先名称 END) WHEN WD_パートナー支払明細.企業区分 = '6' THEN M_メーカー.メーカー名称 END) ELSE D_請求.社名 END"
	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.設定区分 = '1' THEN '固定' WHEN WD_パートナー支払明細.設定区分 = '0' THEN '料率' ELSE '複合' END"	
	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ = '1' THEN '有' END"	
	xStr = xStr & ",CASE WHEN Isnull(WD_パートナー支払明細.課金区分,'0') = '0' THEN '' WHEN WD_パートナー支払明細.課金区分 = '1' THEN '受注' ELSE '商品' END"	
	xStr = xStr & ",WD_パートナー支払明細.関連企業CD"						
	xStr = xStr & " FROM WD_パートナー支払明細 "
	
	xStr = xStr & " LEFT JOIN M_企業 "
	xStr = xStr & " ON M_企業.企業CD = WD_パートナー支払明細.企業CD "	

	xStr = xStr & " LEFT JOIN M_仕入先 "
	xStr = xStr & " ON M_仕入先.仕入先CD = WD_パートナー支払明細.企業CD "

	xStr = xStr & " LEFT JOIN M_メーカー "
	xStr = xStr & " ON M_メーカー.ASPITメーカーCD = WD_パートナー支払明細.企業CD "

	xStr = xStr & " LEFT JOIN M_店舗 "
	xStr = xStr & " ON M_店舗.企業CD = WD_パートナー支払明細.企業CD   and M_店舗.店舗CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=3 "

	xStr = xStr & " LEFT JOIN M_仕入先営業所 "
	xStr = xStr & " ON M_仕入先営業所.仕入先CD = WD_パートナー支払明細.企業CD   and M_仕入先営業所.営業所CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=2 "

	xStr = xStr & " LEFT JOIN D_請求 "
	xStr = xStr & " ON D_請求.企業CD = WD_パートナー支払明細.企業CD and D_請求.企業区分 = WD_パートナー支払明細.企業区分 "
	
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & Request("hidDateTime") & "'"	
'	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	
	xStr = xStr & "ORDER BY WD_パートナー支払明細.優先順位,WD_パートナー支払明細.行番号"

	
	select case cfMkArraySearchData(xStr,agvalTblCnt,agvalTblData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetWkInfo(meisai.asp)" & Err.Description & "【SQL】" & xStr, "Error", "gdf080")
		call asErrorHTML
		exit function
	end select
	
	
	afGetWkInfo=true
	
end function
%>

<%
Function afGetGinkou()
'************************************************************************
'*  関数名　　: function afGetGinkou() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の銀行、銀行支店情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
	Dim xSql

	Dim aplngGinkouShitenCnt
	Dim apstrGinkouShitenTbl()
	Dim aplngGinkouShitenResult			
	
	afGetGinkou = False
	


	xSql = "select M_銀行.銀行名,M_銀行支店.支店名 from M_銀行 left join M_銀行支店 on M_銀行支店.銀行CD = M_銀行.銀行CD and M_銀行支店.銀行支店CD =  " & Request("hidShitenCd")
	xSql = xSql & " where M_銀行.銀行CD = " & Request("selHikiotoshiGinkou")
	xSql = xSql & " order by M_銀行.銀行CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, true)

	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
			aglngGinkouNm = apstrGinkouShitenTbl(0, 0)	
			aglngGinkouSitenNm = apstrGinkouShitenTbl(1, 0)				
	End Select

	afGetGinkou = True
	Exit Function
End Function
%>