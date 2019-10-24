<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : aspitinfo.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ASPITお知らせ自動登録
'*  備考　　　　　: 
'*  更新履歴　　  : 2011/05/18 Rev 11.5.18 新規作成  by T.Yamamura
'************************************************************************
%>

<%
Function aspitinfo(agStrChangeMast, aglngKigyoCd, agStrkigyoNm, agintTenpoCd, agStrTenpoNm, agintFaxNum ,agStrTantoWind, agStrTelNum, agStrMailadd, agIntJoutai)
'************************************************************************
'*  関数名　　: aspitinfo 
'*  版数　　　: 001
'*  機能概要　: ASPITお知らせ自動登録
'*  引数　　　: agStrChangeMast : 変更マスタ
'*            : aglngKigyoCd    : 企業CD
'*            : agStrkigyoNm    : 企業名称
'*            : agintTenpoCd    : 店舗CD
'*            : agStrTenpoNm    : 店舗名称
'*            : agintFaxNum     : FAX番号
'*            : agStrTantoWind  : 担当窓口
'*            : agStrTelNum     : 電話番号
'*            : agStrMailadd    : メールアドレス
'*            : agIntJoutai     : 0:請求　1:緊急
'*  戻り値　　: 0  : 正常終了
'*            : 1  : 対象ユーザなし
'*            : 2  : 異常終了
'*  備考　　　:
'*  更新履歴　: 2011/05/18 Rev 11.5.18 新規作成  by T.Yamamura
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrRiyouKbn
Dim aplngRecCnt
Dim xDateFrom
Dim xDateTo
Dim xTemp()
Dim xKensu
Dim xToukouNo
Dim agstrGetUserResult
Dim agstrGetUserCnt
Dim agstrGetUser()
Dim msgTitle
Dim msgGaiyou
Dim msgNaiyou
Dim agstrJoutai

on error resume next

    'メッセージ作成処理
    '請求時
    if agIntJoutai = "0" then
         if agStrChangeMast = 2 or agStrChangeMast = 3 or agStrChangeMast = 6 then
             'タイトル
             msgTitle = "お客様情報更新通知　※請求情報"
             '概要
             msgGaiyou = aglngKigyoCd & "(" & agStrkigyoNm & ")の請求情報が更新されました。" 
             '内容        
             msgNaiyou = "お客様情報が更新されましたので、ご確認下さい。" & vbCrLf 
             msgNaiyou = msgNaiyou & "また、必要に応じてお客様情報ﾒﾝﾃﾅﾝｽ画面よりﾒﾝﾃﾅﾝｽをお願い致します。" & vbCrLf 
         else
             'タイトル
             msgTitle = "お客様情報更新通知　※請求情報"
             '概要
             msgGaiyou = agintTenpoCd & "(" & agStrTenpoNm & ")の請求情報が更新されました。" 
             '内容        
             msgNaiyou = "お客様情報が更新されましたので、ご確認下さい。" & vbCrLf 
             msgNaiyou = msgNaiyou & "また、必要に応じてお客様情報ﾒﾝﾃﾅﾝｽ画面よりﾒﾝﾃﾅﾝｽをお願い致します。" & vbCrLf 
         end if         
    '緊急時
    else if agIntJoutai = "1" then
             'タイトル
             msgTitle = "お客様情報更新通知　※緊急時連絡先情報"
             '概要
             msgGaiyou = aglngKigyoCd & "(" & agStrkigyoNm & ")の緊急時連絡先情報が更新されました。" 
             '内容        
             msgNaiyou = "お客様情報が更新されましたので、ご確認下さい。" & vbCrLf 
             msgNaiyou = msgNaiyou & "また、必要に応じてお客様情報ﾒﾝﾃﾅﾝｽ画面よりﾒﾝﾃﾅﾝｽをお願い致します。" & vbCrLf 
             msgNaiyou = msgNaiyou & vbCrLf 
             msgNaiyou = msgNaiyou & "【緊急時連絡先情報】" & vbCrLf 
             msgNaiyou = msgNaiyou & "　【緊急】FAX      " & agintFaxNum & vbCrLf 
             msgNaiyou = msgNaiyou & "　【緊急】担当窓口 " & agStrTantoWind & vbCrLf 
             msgNaiyou = msgNaiyou & "　【緊急】電話番号 " & agStrTelNum & vbCrLf 
             msgNaiyou = msgNaiyou & "　【緊急】ﾒｰﾙｱﾄﾞﾚｽ " & agStrMailadd & vbCrLf 
             msgNaiyou = msgNaiyou & "以上" 
         end if
    end if      
      	
	
	'投稿ユーザを取得
	xSql = "SELECT ユーザID,利用者区分,店舗CD "
	xSql = xSql & "FROM M_ユーザ "
    if agIntJoutai = "0" then
	    xSql = xSql & "WHERE お客様情報更新 = '2' "
    else if agIntJoutai = "1" then
	         xSql = xSql & "WHERE お客様情報更新 > '0' "
         end if
    end if      
	xSql = xSql & "AND 企業CD =  " & aglngKigyoCd 
	
	select case agStrChangeMast
	case 2
	    xSql = xSql & " AND 利用者区分 = 2 AND 店舗CD = '0' "
	case 3
	    xSql = xSql & " AND 利用者区分 = 3 "
	case 4
	    xSql = xSql & " AND (利用者区分 = 3 OR 利用者区分 = 4) AND 店舗CD = " & agintTenpoCd
	case 6
	    xSql = xSql & " AND 利用者区分 = 6"
	case 7
	    xSql = xSql & " AND 利用者区分 = 2 AND 店舗CD = " & agintTenpoCd
    end select	

	agstrGetUserResult = cfMkArraySearchData(xSql,agstrGetUserCnt,agstrGetUser,false)
    
	select case cfMkArraySearchData(xSql,agstrGetUserCnt,agstrGetUser,false)
	case SQL_NG
	'DBエラー時の処理
		call csOutputLogTxt(err.number, "afGetWKDataToukousaki(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
	    aspitinfo = 2
		exit Function
	case SQL_DATA_NONE
	    aspitinfo = 1
		exit Function
	end select
 
	'投稿番号取得
	xSql = "SELECT Right('000000' + Convert(Varchar, 最新番号 + 1), 6) "
	xSql = xSql & "FROM M_投稿用採番 WHERE ｺﾝﾃﾝﾂID = 'OSI' "
	select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
	case SQL_NG
	'DBエラー時の処理
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
	    aspitinfo = 2
		exit Function
	case SQL_DATA_NONE
	    aspitinfo = 2
		exit Function
	case SQL_SUCCESS
		xToukouNo=xTemp(0,0)
	end select
		
	objConn.BeginTrans	'トランザクション開始

	'【更新】M_投稿用採番
	xSql = "UPDATE M_投稿用採番 "
	xSql = xSql & "SET 最新番号 = '" & xToukouNo & "' "
	xSql = xSql & ",更新日付 = '" & cfSetDateTime() & "' "
	xSql = xSql & "WHERE ｺﾝﾃﾝﾂID = 'OSI' "
		
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		objConn.RollbackTrans 'ロールバック
	    aspitinfo = 2
		exit Function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
		

	'掲載開始日
		xDateFrom = Date

	'掲載終了日
		xDateTo = DateAdd("m", +1, Date)
		
	'【登録】MP_お知らせ
	xSql = "INSERT INTO MP_お知らせ ("
	xSql = xSql & "投稿番号,利用者区分,対象区分,企業CD,店舗CD,投稿者名称,掲載開始日,掲載終了日"
	xSql = xSql & ",ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,ｶﾃｺﾞﾘCD,重要ﾌﾗｸﾞ,ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ,ﾒｰﾙ送信ﾌﾗｸﾞ,投稿対象区分"
	xSql = xSql & ",ﾕｰｻﾞID,更新日付) VALUES ( "
	xSql = xSql & "'OSI" & xToukouNo & "'" & ",NULL,NULL "
	xSql = xSql & "," & Session("ComCD") & "," & Session("BrcCd")
	xSql = xSql & ",'" & Session("ComName") & "  " & Session("BrcName") & "'"
	xSql = xSql & ",'" & xDateFrom & "','" & xDateTo  & "'"
	xSql = xSql & ",'" & msgTitle & "','" & msgGaiyou & "','" & msgNaiyou & "'"
	xSql = xSql & ",'9','1','1' "
	xSql = xSql & ",'0','5' "
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "')"

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		objConn.RollbackTrans 'ロールバック
	    aspitinfo = 2
		exit Function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	    for xIdx = 0 to (agstrGetUserCnt - 1)	    
	        '【登録】M_お知らせ投稿先
	        xSql = "INSERT INTO M_お知らせ投稿先 ("
	        xSql = xSql & "投稿番号,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID,更新ﾕｰｻﾞID,更新日付) "
            xSql = xSql & " VALUES ('OSI" & xToukouNo & "','0'," & agstrGetUser(1,xIdx)
            xSql = xSql & "," & aglngKigyoCd & "," & agstrGetUser(2,xIdx) & ",'0','" & agstrGetUser(0,xIdx) & "'"
	        xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "' )"
	
	        objConn.EXECUTE xSql,aplngRecCnt
	
	        if err<>0 then
	            'エラー
	    	    call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
	    	    call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		        objConn.RollbackTrans 'ロールバック
	            aspitinfo = 2
		        exit Function
	        else
		        call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	        end if
	     next

	objConn.CommitTrans 'コミット
	aspitinfo = 0
	
End Function
%>
