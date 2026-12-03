-- Nur lesen: Partitionsgrenzen einer Faktentabelle pruefen (vor dem naechsten Lauf)
DECLARE @tab sysname = N'tf_bst_aufenthalt';

-- 1) Anzahl Grenzen je Partitionsfunktion
SELECT spf.name AS pf, COUNT(sprv.boundary_id) AS grenzen,
       MIN(CAST(sprv.value AS bigint)) AS min_grenze, MAX(CAST(sprv.value AS bigint)) AS max_grenze
FROM sys.partition_functions spf
LEFT JOIN sys.partition_range_values sprv ON sprv.function_id = spf.function_id
WHERE spf.name LIKE N'PF[_]%[_]' + @tab
GROUP BY spf.name;

-- 2) Zeilen je Partition mit Grenze (mehrere Monate in einer Partition = Gefahr)
SELECT p.partition_number, CAST(sprv.value AS bigint) AS grenze, SUM(p.rows) AS zeilen
FROM sys.partitions p
JOIN sys.indexes i ON i.object_id = p.object_id AND i.index_id = p.index_id
JOIN sys.partition_schemes ps ON ps.data_space_id = i.data_space_id
LEFT JOIN sys.partition_range_values sprv ON sprv.function_id = ps.function_id AND sprv.boundary_id = p.partition_number
WHERE p.object_id = OBJECT_ID(N'dbo.' + @tab) AND p.index_id IN (0, 1)
GROUP BY p.partition_number, sprv.value
ORDER BY p.partition_number;
