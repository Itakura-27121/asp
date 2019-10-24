<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 物流センターマスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	  : 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<script Language="JavaScript">
<!--<A HREF="title.asp">title.asp</A>
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)

	Dim agstrSettei									
    agstrSettei = Request("chkSettei")				'設定（チェック有）		

	Dim agstrSettei2									
    agstrSettei2 = Request("hidChkSettei")		    '設定2（チェック有）		

	Dim agstrSetteiAll									
	agstrSetteiAll = Request("hidSettei")			'設定（ALL）

	Dim agstrEigyoCd								
    agstrEigyoCd = Request("hidEigyoCd")			'営業所コード		

	Dim agstrEigyoNm								
    agstrEigyoNm = Request("hidEigyoNm")			'営業所名		

	Dim agstrLeadTm
    agstrLeadTm = Request("leadTm")					'リードタイム		

   	Dim agArySettei
	agArySettei = Split(agstrSettei, ",")			'配列_設定（チェック有）

   	Dim agArySettei2
	agArySettei2 = Split(agstrSettei2, ",")		    '配列_設定2（チェック有）

   	Dim agArySetteiAll
	agArySetteiAll = Split(agstrSetteiAll, ",")		'配列_設定（ALL）

   	Dim agAryEigyoCd
	agAryEigyoCd = Split(agstrEigyoCd, ",")         '配列_営業所コード

   	Dim agAryEigyoNm
	agAryEigyoNm = Split(agstrEigyoNm, ",")         '配列_営業所名

    Dim agCount
    agCount = UBound(agArySettei)                   '設定で選択した件数

   	Dim agAryLeadTm
    'リードタイムが未入力の時
    If agstrLeadTm = "" Then
        agAryLeadTm = Split("0", ",")               '配列_リードタイムを再設定
    Else
	    agAryLeadTm = Split(agstrLeadTm, ",")       '配列_リードタイム
    End If

    Dim agCount2
    agCount2 = UBound(agArySettei2)                 '設定で選択した件数2

    Dim agAryNum
    agAryNum = UBound(agAryLeadTm)                  '全データ

	Dim agstrDisable								'Disable用
    agstrDisable = Request("hidDisable")

	Dim agAryDisable
    agAryDisable = Split(agstrDisable, ",")
    
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red>紐付くデータ全てを削除しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
                <BR>
                <BR>
		<%
		agstrButtonname = "削除"

		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
                <BR>
                <BR>
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red>以下の内容を更新しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">

                <BR>
                <BR>
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************

	Dim agIdx

	Dim aplngRecNum									'先頭データナンバー
	aplngRecNum = Request("hidRecNum")	

	Dim aplngKigyoCnt								'仕入先データ数
	Dim apstrResult									'検索結果

    
	'HTML作成
	%>
		  <table border="0" align="center" width="55%">
			<tr>
			  <td NOWRAP align="center">
		        <input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1">
		      </td>
		      
	          <td NOWRAP align="center">
		        <input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subBack">
		      </td>
			</tr>
		  </table>

          <br>

		  <table border="1" align="center" width="55%">
			<tr>
			  <td width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
                <font color="white">物流センターコード</font>
              </td>
           <%If Request("hidPhase") = 8 Then%>
 			  <td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>><% = Request("buturyuCd") %>
			    <INPUT type="hidden" name=hidButuryuCd value="<% = Request("buturyuCd") %>">

		  <%Else%>
 			  <td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>><% = Request("hidButuryuCd") %>
				<INPUT type="hidden" name=hidButuryuCd value="<% = Request("hidButuryuCd") %>">
          <%End If%>
			  </td>				
			</tr>

			<tr>
			  <td width="35%" height="26px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>>
			    <font color="white">物流センター名称</font>
			  </td>
			  <td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>><% = Request("buturyuNm") %>		
					<INPUT type="hidden" name=hidButuryuNm value="<% = Request("buturyuNm") %>">
			  </td>
			</tr>

          </table>

		  <table border="0" align="center" width="55%">
			<tr>
              <td align="left">
                ■営業所選択
              </td>
			</tr>
	      </table>


		  <table border="1" align="center" width="55%">
			<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			  <td width="80px" align="center">
			    <font color="white">コード</font>
			  </td>
			  <td width="590px" align="center">
			    <font color="white">営業所名</font>
			  </td>
			  <td width="140px" align="center">
			    <font color="white">ﾘｰﾄﾞﾀｲﾑ</font>
			  </td>
			</tr>
<%

    '削除の時は agCount2 を使用
    If Request("hidPhase") = 7 Then
        agCount = agCount2
    End If


    for agIdx=0 to agCount
%>

        <! -- 削除の時 -->
        <% If Request("hidPhase") = 7 Then %>
            <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			  <td align="right"><% = agAryEigyoCd(agArySettei2(agIdx))%>
			  </td>
			  <td align="left"> <% = agAryEigyoNm(agArySettei2(agIdx)) %>
			  </td>

            <% If agAryLeadTm(agArySettei2(agIdx)) = " " Then %>
			  <td align="right"><% = agAryLeadTm(agArySettei2(agIdx)) %>日
			  </td>
            <% Else %>
			  <td align="right"><% = agAryLeadTm(agArySettei2(agIdx)) %>日
			  </td>
            <% End If %>

		    </tr>
        <! -- 削除以外 -->
        <% Else %>
  	        <tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			  <td align="right"><% = agAryEigyoCd(agArySettei(agIdx))%>
			  </td>
			  <td align="left"> <% = agAryEigyoNm(agArySettei(agIdx)) %>
			  </td>

            <% If agAryLeadTm(agArySettei(agIdx)) = "" Or agAryLeadTm(agArySettei(agIdx)) = " " Then %>
			  <td align="right"><% = 0 %>日

			  </td>
            <% Else %>
			  <td align="right"><% = agAryLeadTm(agArySettei(agIdx)) %>日

			  </td>
            <% End If %>
		    </tr>
        <% End If %>
		    
<%
	next

%> 
			<INPUT type="hidden" name=hidEigyoCd value="<% = agstrEigyoCd %>">
			<INPUT type="hidden" name=hidEigyoNm value="<% = agstrEigyoNm %>">
			<INPUT type="hidden" name=hidLeadTm value="<% = agstrLeadTm %>">
			<INPUT type="hidden" name=hidDisable value="<% = agstrDisable %>">


			<INPUT type="hidden" name=hidNum value="<% = agAryNum %>">
			<INPUT type="hidden" name=hidInNum value="<% = agCount %>">
			<INPUT type="hidden" name=hidSettei value="<% = agstrSettei %>">
			<INPUT type="hidden" name=hidSettei2 value="<% = agstrSettei2 %>">
			<INPUT type="hidden" name=hidSetteiAll value="<% = agstrSetteiAll %>">
			<INPUT type="hidden" name=hidButtonNm value="<% = agstrButtonname %>">

	      </table>
	</BODY>
	</HTML>
<%
End sub
%>



<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/04 Ver 001 版数を001とする  by 木下
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase

    Dim aplngButyuCd
	aplngButyuCd = Request("buturyuCd")		'画面上で入力した物流ｾﾝﾀｰｺｰﾄﾞ

    Dim apstrButyuNm
	apstrButyuNm = Request("buturyuNm")		'画面上で入力した物流ｾﾝﾀｰ名称
	
	'データ重複チェック
	xStr ="select 物流ｾﾝﾀｰCD from M_物流ｾﾝﾀｰ" 
	xStr = xStr & " where 物流ｾﾝﾀｰCD = " & Request("buturyuCd")
	xStr = xStr & " and 仕入先CD = " & Session("Wk_ComCd")
	objRS.Open xStr,objConn

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>物流センターコード「<% = aplngButyuCd %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
			    <INPUT type="hidden" name=hidButuryuCd value="<% = aplngButyuCd %>">
				<INPUT type="hidden" name=hidButuryuNm value="<% = apstrButyuNm %>">
			    <INPUT type="hidden" name=hidEigyoNm value="<% = apstrButyuNm %>">
			    <INPUT type="hidden" name=hidEigyoCd value="<% = agstrEigyoCd %>">
			    <INPUT type="hidden" name=hidEigyoNm value="<% = agstrEigyoNm %>">
			    <INPUT type="hidden" name=hidLeadTm value="<% = agstrLeadTm %>">
			    <INPUT type="hidden" name=hidDisable value="<% = agstrDisable %>">
			    <INPUT type="hidden" name=hidSettei value="<% = agstrSettei %>">
			    <INPUT type="hidden" name=hidSettei2 value="<% = agstrSettei2 %>">
				<INPUT type="hidden" name="hidPhase" value="3">
                <INPUT type="hidden" name=hidNum value="<% = agAryNum %>">
                <INPUT type="hidden" name=hidDisable value="<% = agstrDisable %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1>
			</FORM>
			</CENTER>
			</TD>
			</TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>



