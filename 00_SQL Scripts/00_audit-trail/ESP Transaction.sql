SELECT 'ACCOUNTING'                AS data_source
     , ais.item_type
     , ais.id
     , ais.order_increment_id
     , ais.invoice_created_at      AS transaction_created_at
     , ais.invoice_type
     , ais.order_item_id
     , ais.order_main_item_erp_sku AS order_erp_sku
     , '<BILL_TO_CODE>'            AS bill_to_code  -- replace with your reporting bill_to_code
     , -1 * ais.price              AS price
     , ais.discount
FROM accounting_import_service ais
WHERE ais.bill_to_code = '<BILL_TO_CODE>'  -- replace with your ESP bill_to_code
#   AND ais.invoice_created_at BETWEEN '2025-01-02' AND '2025-01-09'
  AND ais.invoice_created_at BETWEEN IF(WEEK(CONCAT(DATE_FORMAT(CURDATE(), '%Y-%m'), '-01'), 0) = WEEK(CURDATE(), 0), DATE_FORMAT(CURDATE() - INTERVAL 1 MONTH, '%Y-%m-01'), CONCAT(DATE_FORMAT(CURDATE(), '%Y-%m'), '-01')) AND CURDATE();
