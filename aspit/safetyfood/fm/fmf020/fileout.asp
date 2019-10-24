<%@ LANGUAGE="VBSCRIPT" %>
<%
'************************************************************************
'*  ファイル名      : fileout.asp
'*  版数            : 001
'*  機能概要        : 画像を表示
'*  備考            :
'*  更新履歴        : 2008/12/18 Rev 8.12.18 新規作成  by 土井
'*                  : 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'*				    : 2010/07/21 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="crwcommon.asp"-->

<%
	Dim agKanrenUserID		'仕入先ﾛｸﾞｲﾝ時の関連ﾕｰｻﾞID
	
	call asMain()
	
	'データベース切断
	call cfCloseDatabase
	
sub asMain()
	Dim rs
	Dim xSql		'SQL 
	Dim Kubun
	Dim xTemp
	Dim xData()
	Dim xResult
	Dim agblTblFlg
	
	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	Response.ContentType = "image/gif"
	
	Kubun = Request("hidKUBUN")
	agblTblFlg = Request("hidJishaKUBUN")
   
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	if not(cfConnectDatabase) then  'データベース接続
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(fileout.asp):" & err.Description, "Error","fmf020")
		Response.Write("データベースエラー")
	end if

	'【仕入先ログイン】関連ﾕｰｻﾞIDの存在ﾁｪｯｸ
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
	
		'閲覧モード時、関連付けを行わない
		if Request("hyojiFlg")<>"2" then
			if Not(asGetKanrenUserId()) then exit sub
		end if
		
	end if
	
	if Request("hidHyojiFlg")<>"2" then
		xSql = "SELECT 画像ファイル FROM WM_FDB画像情報 WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & " AND 作成日時 = '" & Request("hidWkTime") & "' "
		
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = xSql & "AND 業者CD=0 "		
		else
			xSql = xSql & "AND 業者CD=" & SESSION("Wk_ComCd") & " "
		end if
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "
		xSql = xSql & "AND 画像区分='G" & Kubun & "'" 
	else
		if agblTblFlg=1 then
			xSql = "SELECT 画像ファイル FROM M_FDB画像情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & Request("gyosyaCd") & " "
		else
		xSql = "SELECT 画像ファイル FROM M_FDB画像情報 "
		xSql = xSql & "WHERE 業者CD=" & Request("gyosyaCd") & " "
		end if
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "
		xSql = xSql & "AND 画像区分='G" & Kubun & "'" 	
	end if
	
 	xResult = cfMkArraySearchData(xSql,xTemp,xData,true)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "SQLｴﾗｰ(fileout.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		Response.Write "異常終了"	
	case SQL_DATA_NONE 'データ無し
		Response.Write("表示する画像はありません")
	
	case SQL_SUCCESS  'データ有り
		Response.BinaryWrite xData(0, 0)
	end select
	
	Response.End
end sub
	
%>