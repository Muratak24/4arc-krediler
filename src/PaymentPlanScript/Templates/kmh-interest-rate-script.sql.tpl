/* KMH faiz oranı değişikliği: {{ AccountCount }} hesap, kullanıcı kodu {{ UserCode }}.
   Listedeki hesaplardan biri COR.ACCOUNT ya da COR.ACCOUNT_DETAIL'da yoksa script hiçbir değişiklik yapmadan durur.
   Tek transaction: etkilenen satır sayısı hesap sayısını tutmazsa ya da hata olursa her şey geri alınır. */
SET XACT_ABORT ON;
BEGIN TRY

DECLARE @EXPECTED INT = {{ AccountCount }};
DECLARE @CNT INT;

DECLARE @LIST TABLE (
    ACCOUNT_BRANCH_CODE INT NOT NULL,
    ACCOUNT_NUMBER      INT NOT NULL,
    ACCOUNT_SUFFIX      INT NOT NULL,
    NEW_RATE            DECIMAL(9,2) NOT NULL,
    UNIQUE CLUSTERED (ACCOUNT_BRANCH_CODE, ACCOUNT_NUMBER, ACCOUNT_SUFFIX)
);

{{ ListInserts }}
SELECT @CNT = COUNT(*)
  FROM @LIST L
 WHERE NOT EXISTS (SELECT 1 FROM COR.ACCOUNT A WITH (NOLOCK)
                    WHERE A.ACCOUNT_BRANCH_CODE = L.ACCOUNT_BRANCH_CODE
                      AND A.ACCOUNT_NUMBER      = L.ACCOUNT_NUMBER
                      AND A.ACCOUNT_SUFFIX      = L.ACCOUNT_SUFFIX)
    OR NOT EXISTS (SELECT 1 FROM COR.ACCOUNT_DETAIL B WITH (NOLOCK)
                    WHERE B.ACCOUNT_BRANCH_CODE = L.ACCOUNT_BRANCH_CODE
                      AND B.ACCOUNT_NUMBER      = L.ACCOUNT_NUMBER
                      AND B.ACCOUNT_SUFFIX      = L.ACCOUNT_SUFFIX);
IF @CNT > 0
    RAISERROR(N'%d hesap COR.ACCOUNT ya da COR.ACCOUNT_DETAIL''da bulunamadı; script hiçbir değişiklik yapmadan durdu.', 16, 1, @CNT);

BEGIN TRAN;

INSERT INTO COR.ACCOUNT_HISTORY
    (
        [ACCOUNT_BRANCH_CODE],
        [ACCOUNT_NUMBER],
        [ACCOUNT_SUFFIX],
        [ACCOUNT_CURRENCY],
        [ACCOUNT_CUSTOMER_RESIDENCE_COUNTRY],
        [ACCOUNT_PRODUCT_CODE],
        [ACCOUNT_SHORT_NAME],
        [AMENDMENT_TYPE],
        [DEBIT_CREDIT_CHARACTER],
        [NEW_ACCOUNT_PRIVATE_NAME],
        [OLD_ACCOUNT_PRIVATE_NAME],
        [ACCURED_INTEREST_AMOUNT],
        [OLD_ADJUSTED_INTEREST_AMOUNT],
        [NEW_ADJUSTED_INTEREST_AMOUNT],
        [OLD_INTEREST_INDEX],
        [NEW_INTEREST_INDEX],
        [OLD_INTEREST_RATE],
        [NEW_INTEREST_RATE],
        [OLD_INTEREST_SPREAD],
        [NEW_INTEREST_SPREAD],
        [OLD_INTEREST_FREQUENCY],
        [NEW_INTEREST_FREQUENCY],
        [INTEREST_DAY],
        [INTEREST_AMENDMENT_VALUE_DATE],
        [MATURITY_AMENDMENT_EXPLANATION],
        [INTEREST_AMENDMENT_EXPLANATION],
        [OLD_MATURITY_DATE],
        [NEW_MATURITY_DATE],
        [OLD_ROLL_TYPE],
        [NEW_ROLL_TYPE],
        [USER_CODE],
        [APPROVAL_CODE],
        [APPROVAL_USER_CODE],
        [COMMIT_DATE_TIME],
        [OLD_BLOCKAGE_CODE],
        [NEW_BLOCKAGE_CODE],
        [OLD_BLOCKAGE_REASON_CODE],
        [NEW_BLOCKAGE_REASON_CODE],
        [OLD_QRESERVATION_AMOUNT],
        [NEW_QRESERVATION_AMOUNT],
        [LAST_UPDATING_CHANNEL_CODE],
        [LAST_UPDATING_TRAN_CODE],
        [LAST_UPDATING_USER_CODE],
        [LAST_UPDATE_DATE],
        [RECORD_STATUS],
        [OLD_MIS_BRANCH_CODE],
        [NEW_MIS_BRANCH_CODE],
        [OLD_ACCOUNT_CLOSED_FLAG],
        [NEW_ACCOUNT_CLOSED_FLAG],
        [OLD_PERSONNEL_ACCOUNT_FLAG],
        [NEW_PERSONNEL_ACCOUNT_FLAG],
        [OLD_PERSONNEL_SALARY_ACCOUNT_FLAG],
        [NEW_PERSONNEL_SALARY_ACCOUNT_FLAG],
        [OLD_RECEIPT_PRINTING_FLAG],
        [NEW_RECEIPT_PRINTING_FLAG],
        [OLD_RECEIPT_LABEL_CHOICE],
        [NEW_RECEIPT_LABEL_CHOICE],
        [OLD_CREDIT_ACCOUNTING_VALUE_DATE],
        [NEW_CREDIT_ACCOUNTING_VALUE_DATE],
        [OLD_DEPOSIT_ACCOUNT_INTEREST_ACCRUAL_FLAG],
        [NEW_DEPOSIT_ACCOUNT_INTEREST_ACCRUAL_FLAG],
        [OLD_INTERNET_TRACING_FLAG],
        [NEW_INTERNET_TRACING_FLAG],
        [OLD_TAX_COLLECTION_FLAG],
        [NEW_TAX_COLLECTION_FLAG],
        [NEW_CAMPAIGN_CODE],
        [OLD_CAMPAIGN_CODE],
        [OLD_CREDIT_MATURITY_DATE],
        [CREDIT_MATURITY_DATE],
        [OLD_INTEREST_ACCRUAL_FREQUENCY_DATE],
        [INTEREST_ACCRUAL_FREQUENCY_DATE],
        [OLD_DEMAND_DEPOSIT_ACCRUAL_FLAG],
        [NEW_DEMAND_DEPOSIT_ACCRUAL_FLAG],
        [OLD_INTEREST_FREQUENCY_DATE],
        [INTEREST_FREQUENCY_DATE],
        [OLD_PRIVATE_ACCOUNT_FLAG],
        [NEW_PRIVATE_ACCOUNT_FLAG],
        [OLD_INTEREST_DISCOUNT_AMOUNT],
        [NEW_INTEREST_DISCOUNT_AMOUNT],
        [OLD_RATE_OVER_AMOUNT],
        [RATE_OVER_AMOUNT],
        [OLD_EXTERNAL_LIMIT],
        [EXTERNAL_LIMIT],
        [OLD_CARD_REQUEST],
        [CARD_REQUEST],
        [NOTARY_ACCOUNT_FLAG],
        [OLD_NOTARY_ACCOUNT_FLAG],
        [SENDING_PUBLIC_NOTARY_FLAG],
        [OLD_SENDING_PUBLIC_NOTARY_FLAG],
        [OLD_INTERNAL_LIMIT],
        [OLD_INTERNAL_RATE],
        [STATEMENT_SENDING_TYPE],
        [OLD_STATEMENT_SENDING_TYPE],
        [STATEMENT_SENDING_PERIOD],
        [OLD_STATEMENT_SENDING_PERIOD],
        [STATEMENT_SENDING_ADDRESS],
        [OLD_STATEMENT_SENDING_ADDRESS],
        [INTERNAL_LIMIT],
        [INTERNAL_RATE],
        [OLD_RATE_OVER_RATE],
        [RATE_OVER_RATE],
        [OLD_RELATED_MANUFACTURER_NUMBER],
        [NEW_RELATED_MANUFACTURER_NUMBER],
        [INTERNAL_REMARKS],
        [OLD_INTERNAL_REMARKS],
        [OLD_CDA_CASH_MATURITY],
        [NEW_CDA_CASH_MATURITY],
        [ACCOUNT_OPEN_REASON],
        [OLD_ACCOUNT_OPEN_REASON]
    )
    SELECT A.ACCOUNT_BRANCH_CODE,
           A.ACCOUNT_NUMBER,
           A.ACCOUNT_SUFFIX,
           CURRENCY_CODE,
           NULL,
           PRODUCT_CODE,
           A.CUSTOMER_NAME,
           'F',
           DEBIT_CREDIT_CHARACTER,
           A.ACCOUNT_PRIVATE_NAME,
           A.ACCOUNT_PRIVATE_NAME,
           B.DEBIT_ACCURED_INTEREST_AMOUNT,
           B.DEBIT_ADJUSTMENT_INTEREST_AMOUNT,
           B.DEBIT_ADJUSTMENT_INTEREST_AMOUNT,
           NULL,
           NULL,
           A.DEBIT_INTEREST_RATE,
           L.NEW_RATE,
           A.DEBIT_INTEREST_RATE_SPREAD,
           A.DEBIT_INTEREST_RATE_SPREAD,
           B.INTEREST_ACCRUAL_FREQUENCY,
           B.INTEREST_ACCRUAL_FREQUENCY,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           '{{ UserCode }}',
           NULL,
           '{{ UserCode }}',
           GETDATE(),
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           'BATCH',
           'BATCH',
           '{{ UserCode }}',
           GETDATE(),
           A.RECORD_STATUS,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           A.CAMPAIGN_CODE,
           A.CAMPAIGN_CODE,
           A.CREDIT_MATURITY_DATE,
           A.CREDIT_MATURITY_DATE,
           NULL,
           NULL,
           NULL,
           NULL,
           B.INTEREST_ACCRUAL_FREQUENCY_DATE,
           B.INTEREST_ACCRUAL_FREQUENCY_DATE,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL,
           NULL
    FROM @LIST L
        INNER JOIN COR.ACCOUNT A
            ON A.ACCOUNT_BRANCH_CODE = L.ACCOUNT_BRANCH_CODE
           AND A.ACCOUNT_NUMBER      = L.ACCOUNT_NUMBER
           AND A.ACCOUNT_SUFFIX      = L.ACCOUNT_SUFFIX
        INNER JOIN COR.ACCOUNT_DETAIL B
            ON B.ACCOUNT_BRANCH_CODE = A.ACCOUNT_BRANCH_CODE
           AND B.ACCOUNT_NUMBER      = A.ACCOUNT_NUMBER
           AND B.ACCOUNT_SUFFIX      = A.ACCOUNT_SUFFIX;
SET @CNT = @@ROWCOUNT;
IF @CNT <> @EXPECTED
    RAISERROR(N'COR.ACCOUNT_HISTORY: %d satır yazıldı, beklenen %d; hiçbir değişiklik yapılmadı.', 16, 1, @CNT, @EXPECTED);

UPDATE A
   SET DEBIT_INTEREST_RATE         = L.NEW_RATE
      ,LAST_UPDATE_DATE            = GETDATE()
      ,LAST_UPDATING_USER_CODE     = '{{ UserCode }}'
      ,LAST_UPDATING_TRAN_CODE     = 'BATCH'
      ,LAST_UPDATING_CHANNEL_CODE  = 'BATCH'
  FROM COR.ACCOUNT A
  INNER JOIN @LIST L ON A.ACCOUNT_NUMBER = L.ACCOUNT_NUMBER
 WHERE A.ACCOUNT_BRANCH_CODE = L.ACCOUNT_BRANCH_CODE
   AND A.ACCOUNT_NUMBER      = L.ACCOUNT_NUMBER
   AND A.ACCOUNT_SUFFIX      = L.ACCOUNT_SUFFIX;
SET @CNT = @@ROWCOUNT;
IF @CNT <> @EXPECTED
    RAISERROR(N'COR.ACCOUNT: %d satır güncellendi, beklenen %d; hiçbir değişiklik yapılmadı.', 16, 1, @CNT, @EXPECTED);

UPDATE B
   SET DEBIT_INTEREST_RATE_IRR     = L.NEW_RATE
      ,LAST_UPDATE_DATE            = GETDATE()
      ,LAST_UPDATING_USER_CODE     = '{{ UserCode }}'
      ,LAST_UPDATING_TRAN_CODE     = 'BATCH'
      ,LAST_UPDATING_CHANNEL_CODE  = 'BATCH'
  FROM COR.ACCOUNT_DETAIL B
  INNER JOIN @LIST L ON B.ACCOUNT_NUMBER = L.ACCOUNT_NUMBER
 WHERE B.ACCOUNT_BRANCH_CODE = L.ACCOUNT_BRANCH_CODE
   AND B.ACCOUNT_NUMBER      = L.ACCOUNT_NUMBER
   AND B.ACCOUNT_SUFFIX      = L.ACCOUNT_SUFFIX;
SET @CNT = @@ROWCOUNT;
IF @CNT <> @EXPECTED
    RAISERROR(N'COR.ACCOUNT_DETAIL: %d satır güncellendi, beklenen %d; hiçbir değişiklik yapılmadı.', 16, 1, @CNT, @EXPECTED);

COMMIT TRAN;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRAN;
    THROW;
END CATCH
