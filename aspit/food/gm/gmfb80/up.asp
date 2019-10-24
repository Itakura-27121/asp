<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : up.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************

	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ

	Dim agstrUserId					'引継ﾕｰｻﾞID

	Dim aglngTotalData				'検索データ総数
	Dim aglngHyoujikensu			'明細部に表示件数
	Dim aglngTaishoFrom				'引継対象期間From
	Dim aglngTaishoTo				'引継対象期間To

	'取得データ列インデックス
	Const COL_KIGYOCD = 0		'企業CD
	Const COL_CENTERCD = 1		'配送部門CD
	Const COL_PATTERNCD = 2		'配送ﾊﾟﾀｰﾝCD
	Const COL_PATTERNNM = 3		'配送ﾊﾟﾀｰﾝ名
	Const COL_NOHINBI = 4		'納品日
	Const COL_TIKUCD = 5		'地区CD
	Const COL_TIKUNM = 6		'地区名
	Const COL_TENPOCD = 7		'店舗CD
	Const COL_TENPONM = 8		'店舗名称
	Const COL_HACCHUBI = 9		'発注日
	Const COL_YASUMIKBN = 10	'休日区分
	Const COL_CENTERNM = 11		'配送部門名
	
	Dim agintUpdPhase
	Dim agintTiku					'地区ﾃﾞｰﾀ
	Dim agintTenpo					'店舗ﾃﾞｰﾀ
	Dim aglngKigyoCd				'引継企業CD
	Dim agstrCenterCd			'配送センターｺｰﾄﾞ
	Dim agstrPatternCd
	Dim agstrHacchu					'発注日
	Dim agstrNouhin					'納品日
	Dim agstrHiduke					'日付
	Dim agintKyujituKbn				'休日区分
	
	Dim agintUpFlg
	
	Dim agintJokenFlg			'表示対象ﾌﾗｸﾞ(0:配送 1:締時間）
	Dim aglngTenpoCnt			'該当店舗数	
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{
	frmIchiran.submit();		
	return true;
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
//	parent.fraUpdate.location.href="../null.asp";
}

//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd	 = ccur(Session("wk_ComCD"))	'引継業者CD
	agstrUserId		 = Session("LogonID")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpdPhase	 = Request("hidUpdPhase")
	
	agstrCenterCd	 = Request("selCenterList")
	agstrPatternCd	 = Request("selPatternList")
	agintKyujituKbn  = Request("selKyujituKbnList")
	agintTiku        = Request("selTiku")
	agintTenpo       = Request("selTenpo")
	agstrNouhin		 = Request("hidNouhin")					'納品日
	agstrHacchu		 = Request("hidHacchu")					'発注日
	agintJokenFlg	 = Request("rdoJoken")			
	
	if (afUpdate=false) then exit sub
	call cfCloseDatabase		'データベース接続解除

End sub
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apstrMeisaiData		'更新内容
Dim xSql
Dim agintCnt
Dim agstrTbl()
Dim agDataRes			'検索結果
Dim xSysDate

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	afUpdate=false
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	objConn.BeginTrans'ﾄﾗﾝｻﾞｸｼｮﾝ

	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	If agintUpdPhase<>"1" Then
		agstrCenterCd	 = Request("hidCenterList")
		agstrPatternCd	 = Request("hidPatternList")
		agintKyujituKbn  = Request("hidKyujituKbnList")
		agintTiku        = Request("hidTikucd")
		agintTenpo       = Request("hidTenpocd")
		agstrNouhin		 = Request("hidNouhin")					'納品日
		agstrHacchu		 = Request("hidHacchu")					'発注日
	End If
	
	Select Case agintUpdPhase
	Case "2" '削除時
	
		'****** Delete ******
		xSql = "DELETE FROM M_配送ｶﾚﾝﾀﾞ"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
		xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
		xSql = xSql & " AND 納品日='" & agstrNouhin & "'"
		xSql = xSql & " AND 地区CD=" & agintTiku
		xSql = xSql & " AND 店舗CD=" & agintTenpo
			   
		objconn.execute xSql
	
		if err<>0 then'異常終了
			xErrFlg = 1
			 objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(SQL_NG)
			exit function
		end if

	Case Else  '登録/更新時
		'****** Select ******
		xSql = "SELECT * FROM M_配送ｶﾚﾝﾀﾞ"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
		xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
		xSql = xSql & " AND 納品日='" & agstrNouhin & "'"
		xSql = xSql & " AND 地区CD=" & agintTiku
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		If agintKyujituKbn="0" Then	'休日
			xSql = xSql & " AND 発注日=''"
		Else
			xSql = xSql & " AND 発注日<>''"
		End IF	

		agDataRes=cfMkArraySearchData(xSql,agintCnt,agstrTbl,False)
   		select case agDataRes
		case SQL_NG				'エラー
			call asMessageHTML(SQL_NG)
			exit function
		case SQL_SUCCESS		'正常
			if agintUpdPhase="1" Then '登録時
				call asMessageHTML(4) 
				exit function
			else	'更新時
				'****** Update ******
				xSql = "UPDATE M_配送ｶﾚﾝﾀﾞ SET"
				xSql = xSql & " 発注日='" & agstrHacchu & "'"
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
				xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
				xSql = xSql & " AND 納品日='" & agstrNouhin & "'"
				xSql = xSql & " AND 地区CD=" & agintTiku
				xSql = xSql & " AND 店舗CD=" & agintTenpo
			end if
		case SQL_DATA_NONE		'検索データ無し
			if agintUpdPhase="1" Then '登録時
				'****** Insert ******
				xSql = "INSERT INTO M_配送ｶﾚﾝﾀﾞ("
				xSql = xSql & "企業CD," 
				xSql = xSql & "配送部門CD," 
				xSql = xSql & "配送ﾊﾟﾀｰﾝCD," 
				xSql = xSql & "納品日," 
				xSql = xSql & "地区CD," 
				xSql = xSql & "店舗CD," 
				xSql = xSql & "発注日," 
				xSql = xSql & "ﾕｰｻﾞID,更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & aglngKigyoCd & "," 
				xSql = xSql & agstrCenterCd & ","
				xSql = xSql & agstrPatternCd & ","
				xSql = xSql & "'" & agstrNouhin & "',"
				xSql = xSql & agintTiku & ","
				xSql = xSql & agintTenpo & ","
				if agintKyujituKbn="1" Then
					xSql = xSql & "'" & agstrHacchu & "',"
				else
					xSql = xSql & "'',"
				end if	
				xSql = xSql & "'" & agstrUserId & "',"
				xSql = xSql & "'" & xSysDate & "')"
			else	'更新時
				call asMessageHTML(5) 
				exit function
			end if
		end select
	End Select
	
	objconn.execute xSql

	if err<>0 then				'異常終了
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		call asMessageHTML(SQL_NG)
		exit function
	end if
	
	objConn.CommitTrans				'ｺﾐｯﾄ
	call asMessageHTML(agintUpdPhase)

	afUpdate=true

end function
%>

<%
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
		case 1
			apstrMsg = "登録が完了しました"
		case 2
			apstrMsg = "削除が完了しました"
		case 3
			apstrMsg = "更新が完了しました"
		case 4
			apstrMsg = "既に登録されています"
		case 5
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case SQL_DATA_NONE
			apstrMsg = "検索データがありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>

	<table width="250px" BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
		<tr>
			<td width="50%">
				<input type="button"value="配送登録へ" style="WIDTH:100%" onclick="frmHaiso.submit();" id="btnChg" name="btnChg">
			</TD>
			<td width="50%">
				<input type="button"value="締時間登録へ" style="WIDTH:100%" onclick="frmShime.submit();" id="btnChg" name="btnChg">
			</TD>
		</tr>
		</TD>
	</table>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
		<form action="nyuryoku_shime.asp" method="post" name="frmShime" target="_self" onsubmit="return false"></form>
		<form action="nyuryoku.asp" method="post" name="frmHaiso" target="_self" onsubmit="return false"></form>
	</body>
	</html>
<%
end sub
%>