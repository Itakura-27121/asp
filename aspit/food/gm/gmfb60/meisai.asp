<%@ Language=VBScript %><% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : meisai.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
Response.Buffer = TRUE 
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function CommandOK()
{
	parent.fraCommand.koushinimg.src="../images/koushin.gif";
	parent.fraCommand.koushinimg.disabled=false;
}

function CommandNo()
{
	parent.fraCommand.koushinimg.src="../images/koushin_disable.gif";
	parent.fraCommand.koushinimg.disabled=true;
}

//-->
</script>

<%
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agstrSessionID
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agstrSql
Dim agintPhase

Dim agvalTblData()				'検索結果データ配列
Dim apvalTblCnt					'検索結果データ件数
Dim agstrCenterData()			'検索結果データ→M_店舗
Dim aglngCenterCnt				'検索結果件数(店舗)
Dim agDataSetTbl()				'データ保存配列
Dim agDataSetCnt				'データ保存配列
Dim agvalGouData()				'検索結果データ配列
Dim apvalGouCnt					'検索結果データ
Dim agblnResultFlg				'検索結果

call asMain
call cfCloseDatabase	'接続解除


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintIdx
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	agintPhase = request("hidPhase")

	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo = session("wk_BrcCD")	'店舗CD

	if not(cfConnectDatabase) then		'データベース接続
		call asMessageHTML(SQL_NG)		'接続エラー
		exit sub
	end if
	
	if agintPhase = "0" then				
	'----更新ボタン押下時----
		objConn.BeginTrans				'ﾄﾗﾝｻﾞｸｼｮﾝ

		if not(FncKoushin) then exit sub		'M_配送店舗設定の更新/追加
		
		objConn.CommitTrans				'ｺﾐｯﾄ
		
		call asMessageHTML(0)
	else								
	'----初回時----
		if Not(Meisai_Set) then exit sub		'店舗名称セット
		if Not(afGetMasterData) then exit sub	'配送センターComboBoxセット
		call SetHTML
	end if
	
end sub

function Meisai_Set
'************************************************************************
'*  関数名　　: function Meisai_Set() 
'*  版数　　　: 001
'*  機能概要　: 店舗セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xIntIdx
	Dim agData()			
	Dim agCnt				
	
	Meisai_Set=false
	
	'SQL文作成
	agstrSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_配送店舗設定.配送部門CD"
	agstrSql = agstrSql & " FROM M_店舗 LEFT JOIN M_配送店舗設定"
	agstrSql = agstrSql & "   ON (M_配送店舗設定.企業CD=M_店舗.企業CD) AND (M_配送店舗設定.店舗CD = M_店舗.店舗CD)" 
	agstrSql = agstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	agstrSql = agstrSql & "   AND M_店舗.店舗区分<>2" 
	agstrSql = agstrSql & " ORDER BY M_店舗.店舗CD,M_店舗.店舗区分"   

	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,false)
	case SQL_SUCCESS			'正常
	case SQL_NG					'エラー
		asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE			'検索データ無し
		asMessageHTML(1)
		exit function
	end select	
	
	Meisai_Set=true
	
end function

function afGetMasterData()
'************************************************************************
'*  関数名　　: afGetMasterData
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetMasterData=false

	'店舗マスタチェック
	agstrSql = " SELECT 店舗CD,店舗名称 FROM M_店舗" & _
			   " WHERE M_店舗.企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分=2" & _
			   " ORDER BY 店舗CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngCenterCnt,agstrCenterData,false)

	Select Case agblnResultFlg
	case SQL_NG
	'エラー
		call asMessageHTML(SQL_NG)
		exit function
	end select	
	
	afGetMasterData = true

End Function

function FncKoushin()
'************************************************************************
'*  関数名　　: FncKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　: 無し
'*  戻り値　　: False:エラー True:正常
'*  備考　　　: 『選択なし:削除』『データなし:登録』『データあり：更新』
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xSql
Dim xIdx
Dim xSysDate
Dim xTemp
Dim xData()
Dim xTenpoCD
Dim xCenterCD
Dim apintRecCont	'更新レコード件数

	FncKoushin = false
	
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	xTenpoCD  = Split(Request("hidTenpoCd"),",")
	xCenterCD = Split(Request("selCenter"),",")

	for xIdx=0 to ubound(xTenpoCD)
		
		if trim(xCenterCD(xIdx))="NOSELECT" then

			xSql = "DELETE FROM M_配送店舗設定 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & trim(xTenpoCD(xIdx))

			objconn.execute xSql,apintRecCont

			if err<>0 then				'異常終了
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asMessageHTML(SQL_NG)
				exit function
			end if

		else
			'配送店舗設定マスタチェック
			xSql = " SELECT 店舗CD FROM M_配送店舗設定" & _
				   "  WHERE 企業CD=" & aglngKigyoCd & _
				   "    AND 店舗CD=" & trim(xTenpoCD(xIdx))

			select case cfMkArraySearchData(xSql,xTemp,xData,false)
			case SQL_NG			'エラー
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE	'データなし
			'****** Insert ******
				xSql = " INSERT INTO M_配送店舗設定"
				xSql = xSql & " (企業CD,店舗CD,配送部門CD,"
				xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
				xSql = xSql & " VALUES ("
				xSql = xSql & aglngKigyoCd & ","
				xSql = xSql & trim(xTenpoCD(xIdx)) & ","
				xSql = xSql & cfSetZero(trim(xCenterCD(xIdx))) & ","
				xSql = xSql & "'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & xSysDate & "')"

				objconn.execute xSql,apintRecCont

				if err<>0 then				'異常終了
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asMessageHTML(SQL_NG)
					exit function
				end if
				
			case SQL_SUCCESS	'データあり
			'****** Update ******
				xSql = " UPDATE M_配送店舗設定 SET"
				xSql = xSql & " 配送部門CD=" & cfSetZero(trim(xCenterCD(xIdx))) & ","
				xSql = xSql & " ﾕｰｻﾞID='" & Session("LogonID") & "',"
				xSql = xSql & " 更新日付='" & xSysDate & "'"
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql & " AND 店舗CD=" & trim(xTenpoCD(xIdx))

				objconn.execute xSql,apintRecCont

				if err<>0 then				'異常終了
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asMessageHTML(SQL_NG)
					exit function
				end if

			end select	
			CALL csInsLog(1,xSql,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	next		

	FncKoushin = true

end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim xIdx

%>
<body onload="CommandOK();">
	<table  height="100%" width="100%" align=center valign="middle">
	<tr><td align="center">
		<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidstart=<%=request("hidstart")%>&amp;nextjyoken=<%=request("nextjyoken")%>">
		<table ALIGN="center" WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
			<tr height="24px">
				<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">店舗名</font></td>
				<td bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">配送センター名</font></td></tr>
				<%for xIdx = 0 to apvalTblCnt-1%>
				<%'店舗名称%>
					<tr height="24px">
						<td bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=agvalTblData(1,xIdx)%>
						<INPUT type="hidden" name="hidTenpoCd" value="<%=agvalTblData(0,xIdx)%>"></td>		
				<%'配送センター名称%>
						<td noWrap HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
							<select size="1" name="selCenter" style="WIDTH:100%">
								<%call csMakeList(agstrCenterData,0,1,agvalTblData(2,xIdx),true,aglngCenterCnt)%>
							</select></td>
							<INPUT type="hidden" name="hidCenterCd" value="<%=agvalTblData(2,xIdx)%>">		
				<%next%>	
		</table>
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<input type="hidden" name="hidTenpo" value="<%=agintTenpo%>">
		</form>
	</td></tr></table>		
</body>
</html>
<%	
	SetHTML = SQL_SUCCESS
end function

sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "更新登録が正常に完了しました"
		case 1
			apstrMsg = "店舗マスタが存在しません"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	'HTML作成
	
	%>	
	<body onload="CommandNo();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
