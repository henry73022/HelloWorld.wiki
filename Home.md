CCVOCRImp(一般卡批次進件)  徵審邏輯筆記  (D:\Batch_VB\CCVOCRImp)

(A)當之前推關卡失敗時，程式執行時在推一次關卡

1.開啟程式後程式進入點Module1.vb 執行 job.exec()方法執行排程

2.CCVOCRImpJob的exec()方法後會先執行OCRImpMonitor方法

3.OCRImpMonitor方法先查詢DB_Credit資料庫的WF_FlowCase表(條件為WF_FlowCase.FlowCurrStepID = 'CCV0000' & WF_FlowCase.FlowCaseStatus = 'Open')

4.透過條件查詢出來的資料，透過若PaperID有值，查詢CCSDB資料庫的CC_ApplyCaseExamine表(查詢條件:PaperID = RefNBR)

5.如果CC_ApplyCaseExamine查詢出的資料筆數大於0筆，CC_ApplyCaseExamine的ImportFlowState欄位的值不為空代表這筆資料之前推關卡有失敗，因此將WF_FlowCase的Row、CC_ApplyCaseExamine的ImportFlowState值傳入CV_TwoGoNextStep方法執行預存程序推關卡


(B)執行方法(1.A:OCR() 2. B:不齊件補件區() 3. TOGO())
1.OCR區塊
【1】USERDB資料庫tbl_OCRXML_M_OCRUP1表查詢ToCMS=0(未進件)的資料
【2】查詢出未進件的資料後跑迴圈
【3】根據tbl_OCRXML_M_OCRUP1表的DATA_LINE值執行流程得到CC_ApplyCreditCardTemp表
【4】根據CC_ApplyCreditCardTemp表RefNBR的值執行關卡推進作業(進件成功將tbl_OCRXML_M_OCRUP1表的ToCMS設為1表示進件成功，進件失敗將ToCMS設為9表示重覆進件)

(C)執行TOGO監聽匯入作業
【1】查詢WF_FlowCase表條件為FlowCaseRow.FlowCurrStepID = "CCV0200" and FlowCaseRow.FlowCaseStatus = "Open"
【2】跑迴圈取查尋出的PaperID值，透過PaperID(CC_ApplyCase的RefNBR = PaperID)值查詢CCSDB資料庫的CC_ApplyCase表
【3】如果查詢出的CC_ApplyCase筆數大於0，透過CheckAddBankCus方法確認是否已加入本行客戶(如果已加入本行客戶，將USERDB的tbl_ToGo_M_CardApply表的Iweb_St值設為2【處理中】，回報monitor系統，Update CC_ApplyCaseExamine set CVStatus=’4’)
【4】執行CV_TwoGoNextStep方法推流程


-------------------------------------------

CCJCICQryJob(聯徵紀錄查詢請求) 邏輯筆記


1.開啟程式後程式進入點Module1.vb 執行 job.exec()方法執行排程
2.查詢CCSDB的SC_SysConfig表(where ParmName = 'CCJCICUserID')，取第一筆資料的ParmValue當作admUID(建立資料的人員ID)
3.執行addBatchResult方法將startTStamp(現在時間)、admUID(建立資料的人員ID)資料insert到CCSDB的SC_BatchResult表


4.執行procReInitErrSEQ(JCIC狀態碼為E開頭時，自動重新查詢機制)，將查詢出的資料跑迴圈加入到定義的errJobLst(As New List(Of beCC_JCIC_SEQ.Row))中
5.跑完迴圈後，再跑迴圈將errJobLst的beCC_JCIC_SEQ.Row取出來，
  判斷該筆資料是否為當天內的案件(如果是當天內的案件需執行reInitialSEQ方法)
  reInitialSEQ初始化CC_JCIC_SEQ與CC_ApplyCaseExamine的內容，將兩張表的狀態更新為重新查詢*(
  CC_JCIC_SEQ:JCIC查詢批次明細檔
  CC_ApplyCaseExamine:徵信案件作業結果檔(單筆)



6.(左岸卡、一般卡、永調卡流程)：找出WF_FlowCase表中
              (FlowID='CBCJ000' and FlowCurrStepID='CBCJ000')的資料
  對結果資料逐筆 Init 再 Send 再 Update(有申編(PaperID)可做KEY)

  Init  ：(根據產品代碼productID)進SC_SysConfig(參數設定檔)找到該卡的ParmValue ->itemNameList
          (根據申編PaperID)進CC_ApplyCase(申請案件主檔)找出TABLE --> tmpDT(存放根據申編查詢出來的CC_ApplyCase表資料)
	  (根據申編refNBR查詢CC_JCIC_SEQ表AcRefNbr = refNBR)進CC_JCIC_SEQ(JCIC查詢批次明細檔)找出TABLE --> currJobList
	
	  itemNameList逐筆確認ParmValue 依條件新增資料於 currJobList
	  最後將currJobList資料 Insert 入 CC_JCIC_SEQ
  Send  ：(根據根據產品代碼productID查詢出CC_JCIC_SEQ表AcRefNbr = productID)進CC_JCIC_SEQ(JCIC查詢批次明細檔)找出TABLE --> currJobList
	  currJobList 開始 SEND ， Status = Init的
	  更新CC_JCIC_SEQ 把狀態改為 SEND

  Update：CC_JCIC_SEQ "全部"完成後回頭更新 CC_ApplyCase

7.更新SC_BatchResult表(批次執行結果檔)


重點:
1.如果(a)JCIC狀態碼為E開頭、(b)超過60分鐘且eJCIC尚未回寫[status]、(c)當天的查詢項目
    將CC_JCIC_SEQ(JCIC查詢批次明細檔)、CC_ApplyCaseExamine(徵信案件作業結果檔(單筆))兩張表的狀態更新為重新查詢

2.從WF_FlowCase表獲取FlowCurrStepID=CBCJ000,CCVJ000,CDAJ000(左岸卡、一般卡、永調卡流程)的資料，
  執行Init初始化資料，將資料Insert 入 CC_JCIC_SEQ

3.將CC_JCIC_SEQ表JCIC_Status為【INIT】更新為【SEND】

4.CC_JCIC_SEQ "全部"完成後回頭更新 CC_ApplyCase

5.更新SC_BatchResult表(批次執行結果檔)
   

--------------------------------------------------------

CCJCICRcvJob(聯徵紀錄查詢結果)邏輯筆記

1.從WF_FlowCase表分別取得取得關卡CBCJ000(左岸卡)、CCVJ000(信用卡一般卡)、CDAJ000(永調一般卡)的案件

2.根據WF_FlowCase表查出的資料逐筆取出PaperID(申編)，利用PaperID值查詢CC_JCIC_SEQ表放入List

3.逐筆取出List內的CC_JCIC_SEQ(JCIC查詢批次明細檔，接收查詢)
(A)根據CreateDate判斷距離送出查詢未超過18分鐘，則跳過此案件
(B)判斷JCIC_Status的值是否為【Sent】
(C)如果JCIC_Status的值為【Sent】，根據JCIC_Seq_No的值從SMARTCRD25資料庫取出JCIC的狀態，更新CC_JCIC_SEQ表

4.逐筆取出List內的CC_JCIC_SEQ(JCIC查詢批次明細檔，更改狀態)
(A)根據PaperID查詢CC_JCIC_SEQ表取得資料筆數 =>cntAll
(B)查詢CC_JCIC_SEQ表JCIC_Status值為【D0000】成功的筆數 =>cntRved
(C)判斷是否都接收(cntAll <> 0 AndAlso cntAll = cntRved)，更新CC_ApplyCaseExamine、發送通知
(D)CBCJ000的案件需跳關卡

5.更新SC_BatchResult



















