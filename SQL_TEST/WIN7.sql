UPDATE a
SET
    a.takeaway_brutto    = ROUND(p.amount * 0.9464, 0),
    a.takeaway_netto     = ROUND(ROUND(p.amount * 0.9464, 0) / 1.06, 2),
    a.takeaway_taxamount = ROUND(p.amount * 0.9464, 0) - ROUND(ROUND(p.amount * 0.9464, 0) / 1.06, 2),
    a.takeaway_taxrate   = 0.06,
    a.takeaway_taxid     = 2,
    a.istakeaway         = 1
FROM articles a
INNER JOIN prices p ON a.id = p.articleid
WHERE
    p.pricelvl      = 1
    AND p.amount    IS NOT NULL
    AND a.groupid   IN (2950)
    AND a.IsDeleted = 0;
