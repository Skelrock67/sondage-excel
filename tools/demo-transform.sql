-- Transformation SQL : comptage de propositions par attribution, trié.
SELECT attribution, COUNT(*) AS nb
FROM data
GROUP BY attribution
ORDER BY attribution;
