SELECT 'REWARD'                                        AS data_source
     , rgls.reward_type                                AS item_type
     , rgls.id
     , rch.order_increment_id
     , rgls.created_at                                 AS transaction_created_at
     , IF(rgls.transaction_type = 'USED', 'INV', 'CM') AS invoice_type
     , rgls.sales_order_item_id                        AS order_item_id
     , rgls.order_erp_sku
     , rgls.bill_to_code
     , rgls.amount                                AS price
     , NULL                                            AS discount
FROM reward_general_ledger_service        rgls
     INNER JOIN reward_calculation_line   rcl ON rgls.sales_order_item_id = rcl.item_id
     INNER JOIN reward_calculation_header rch ON rcl.header_id = rch.header_id
WHERE rgls.transaction_type IN ('USED', 'REFUNDED')
  AND rgls.created_at BETWEEN IF(WEEK(CONCAT(DATE_FORMAT(CURDATE(), '%Y-%m'), '-01'), 0) = WEEK(CURDATE(), 0), DATE_FORMAT(CURDATE() - INTERVAL 1 MONTH, '%Y-%m-01'), CONCAT(DATE_FORMAT(CURDATE(), '%Y-%m'), '-01')) AND CURDATE();