<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業態別オーダーブックマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/01 Ver 001 版数を001とする  by 大谷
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

<SCRIPT Language="JavaScript">
<!--

function afNextUpdateMsg()
{

	if (frmMeisai.hidUpFlg.value==1) {
	
		if (confirm("編集されています、更新しますか？")==false){
			
			frmMeisai.hidUpFlg.value=0;
		}
	}

	frmMeisai.submit();		
	
}


function afUpdateMsg()
{

	if (confirm("更新しますか？")==false){
		
		return false;

	}else{
	
		frmMeisai.hidUpFlg.value=2;
	
	}
	
	frmMeisai.submit();		
	
}


-->
</SCRIPT>
</HEAD>

<%
	const MEISAIKENSU = 10	'明細表示件数

	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintRcdCnt			'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agstrKensakuNm		'検索条件名称
	Dim agstrSQL			'SQL文
	Dim agintKensakuHoko	'検索方向
	Dim agstrMeisaiData		'明細データ
	
	Dim aglngKigyoCd		'企業CD
	Dim aglngGyotaiCd		'業態CD
	Dim agdblDaibunrui		'大分類CD
	
	Dim agstrSysDate		'システム日付
	
	
	
	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'システム日付取得
	agstrSysDate=cfSetDatetime()
	
	aglngKigyoCd = Session("wk_ComCD")			'企業コード
	aglngGyotaiCd = Request("hidGyotaiCd")		'業態コード
	agdblDaibunrui = Request("hidDaibunruiCd")	'大分類コード

	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData

	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")
		
		
	end select
	
	
end sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku		'選択区分
Dim apintMainichi		'毎日区分
Dim apintMeisaiCnt		'明細件数


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false


	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")

	'明細件数セット
	apintMeisaiCnt = Request("hidMeisaiCnt")

	
	for apintIndex = 0 to apintMeisaiCnt
		'選択区分
		if (Request("chkSentaku" & apintIndex)="") then
			apintSentaku=1	'未選択
		else
			apintSentaku=0	'選択
		end if
		
		'毎日発注
		if (Request("chkMainichi" & apintIndex)="") then
			apintMainichi=1	'以外
		else
			apintMainichi=0	'毎日
		end if
	
		'明細データセット（食材CD・選択区分・毎日区分・優先順位）
		agstrMeisaiData = agstrMeisaiData & right("0000000000000" & Request("hidShokuzaiCd" & apintIndex),13) & apintSentaku & apintMainichi & right("0000" & Request("txtJuni" & apintIndex),4)
	
	next
	
	
	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = 15
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_業態ｵｰﾀﾞｰﾌﾞｯｸ更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("GyoutaiCd",3,1,,aglngGyotaiCd)			'業態CD
		.Parameters.Append .CreateParameter("MeisaiData",200,1,380,agstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,apintMeisaiCnt+1)		'明細カウント
		.Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))		'ﾕｰｻﾞｰID
		.Parameters.Append .CreateParameter("UpdDate",200,1,19,agstrSysDate)		'更新日付
		
		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
		objConn.BeginTrans			
		Err.number = 0
		

		'実行
		.Execute
		If Err.number = 0 Then
			objConn.CommitTrans		'ｺﾐｯﾄ
		Else
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call asMsgHTML("更新に失敗しました","")
			exit function
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'企業マスタにデータナシ
			call asMsgHTML("ユーザーにより企業マスタのデータが削除されています。","検索をやり直してください。")
			exit function
		
		case 200
		'業態マスタにデータナシ
			call asMsgHTML("ユーザーにより業態マスタのデータが削除されています。","検索をやり直してください。")
			exit function

		case 300
		'企業食材マスタにデータナシ
			call asMsgHTML("ユーザーにより企業食材マスタのデータが削除されています。","検索をやり直してください。")
			exit function		
		end select
		
	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	afUpdate=true
	
	
end function
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'検索開始レコード位置設定 
	agintRcdNum = Request("hidRcdNumber")
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0


	'SQL文（ストアドプロシージャ使用）
	agstrSQL="execute PM_業態ｵｰﾀﾞｰﾌﾞｯｸ取得 " & aglngGyotaiCd & " , " & aglngKigyoCd & ", " & agdblDaibunrui & ", '" & left(agstrSysDate,10) & "'"
	
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,MEISAIKENSU,agintRcdNum,agintRcdCnt,agvalTblData,true)
	

	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データはありませんでした","")
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

	case SQL_NG
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		
	'HTML文作成
	case else
		call asEditHTML
	end select


end sub
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apintI

	'HTML作成
	%>
	<BODY OnLoad="frmMeisai.chkSentaku0.focus();">

	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=770>
		<TR>

			<TD width=20% >　</TD>
			<TD width=60% align=center>

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25%>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>			
					</TD>

					<TD width=50%>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %>>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>

						</TABLE>	
					</TD>
					<TD width=25%>　</TD>
					</TR>
				</TABLE>			


<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();}">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>　
					</TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();}">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();}">
					</TD>
					</TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25% align=right>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>
					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();}">
					</TD>
					</TR>
				</TABLE>			
<%	
		end select
%>

			</TD>

			<TD width=20% align=right>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<TR>
					<TD>
						<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px" width=75 
						onclick="if (afNumChk()){afUpdateMsg();}">
					</TD>

					<TD>
						<INPUT type="reset" value="入力リセット" name=btnReset style="WIDTH: 75px" width=75>
					</TD>
					</TR>
				</TABLE>
					
			</TD>

		</TR>
	
	</TABLE>


	
	<!--見出し・明細部-->
	<TABLE WIDTH="770px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR>
			<TD width=90px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>食材コード</FONT>
			</TD>
			<TD width=250px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>食材名</FONT>
			</TD>
			<TD width=100px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>規格</FONT>
			</TD>
			<TD width=90px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>業者食材コード</FONT>
			</TD>
			<TD width=70px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>単価</FONT>
			</TD>
			<TD width=40px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>選択</FONT>
			</TD>
			<TD width=70px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>毎日発注</FONT>
			</TD>
			<TD width=60px height=14px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>優先順位</FONT>
			</TD>
		</TR>
		
		<%
		apintI = 0
		Do until apintI > ubound(agvalTblData,2)
			%>
			<TR height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
				<!--食材CD-->
				<TD width=90px height=10px align=right><% = agvalTblData(0,apintI) %></TD>
				<!--食材名-->
				<TD width=250px height=10px><% = cfSetSpace(agvalTblData(1,apintI)) %></TD>
				<!--規格-->
				<TD width=100px height=10px><% = cfSetSpace(agvalTblData(3,apintI)) %></TD>
				<!--業者食材CD-->
				<TD width=100px height=10px align=right><% = agvalTblData(2,apintI) %></TD>
				<!--単価-->
				<TD width=70px height=10px align=right><% = formatnumber(agvalTblData(4,apintI),0) %></TD>
				<!--選択-->
				<TD width=40px height=10px align=center>
					<%	if (agvalTblData(5,apintI)="1") then %>
							<INPUT name="chkSentaku<%=apintI%>" type=checkbox value=1 
								   onclick=frmMeisai.hidUpFlg.value=1;>
					<%	else %>
							<INPUT name="chkSentaku<%=apintI%>" type=checkbox value=1 
								   onclick=frmMeisai.hidUpFlg.value=1; checked >
					<%	end if %>
					
				</TD>
				<!--毎日発注-->
				<TD width=70px height=10px align=center>
					<%	if (agvalTblData(6,apintI)="1") then %>
							<INPUT name="chkMainichi<%=apintI%>" type=checkbox value=1 
								   onclick=frmMeisai.hidUpFlg.value=1;>		
					<%	else %>
							<INPUT name="chkMainichi<%=apintI%>" type=checkbox value=1 
								   onclick=frmMeisai.hidUpFlg.value=1; checked>
					<%	end if %>
					
				</TD>
				<!--優先順位-->
				<TD width=60px height=10px align=center>
					<INPUT name="txtJuni<%=apintI%>" style="text-align:right" style="WIDTH: 60px" maxlength="4" 
					value=<% = cfSetZero(agvalTblData(7,apintI)) %> onchange=frmMeisai.hidUpFlg.value=1;>
				</TD>
			</TR>
				
			<%
							  
			apintI = apintI + 1
		Loop
		%>
	</TABLE>

	<INPUT type="hidden" name="hidGyotaiCd" value=<% = aglngGyotaiCd %>>
	<INPUT type="hidden" name="hidDaibunruiCd" value=<%= agdblDaibunrui %>>
	<INPUT type="hidden" name="hidKensakuHoukou">
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>
	
		
	<%
	for apintI=0 to ubound(agvalTblData,2)
	%>
	
		<INPUT type="hidden" name="hidShokuzaiCd<%=apintI%>" value=<% = agvalTblData(0,apintI) %>>
	<%
	next
	%>
	
	
	</form>
	</CENTER>
	
	</BODY>
	

	</HTML>
	
<script language="JavaScript">
<!--
function afNumChk()
{

	<% 
		 
	 for apintI = 0 to ubound(agvalTblData,2)
		csIsNumeric "document.frmMeisai.txtJuni" & apintI 
		csMinusChk "document.frmMeisai.txtJuni" & apintI 
	 next
	%>
	
	return true;
			
}
-->
</script>
<%
end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>