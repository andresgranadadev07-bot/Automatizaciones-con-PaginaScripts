SELECT 
    COALESCE(COUNT(DISTINCT 
        CASE 
            WHEN (`RESPONSABLE` = 'CCOT' 
                  AND `ESTADO` IN ('NO COMPLETADO', 'PENDIENTE'))
            THEN `OT`
            WHEN (`RESPONSABLE` <> 'CCOT' 
                  AND `COD_RAZON_RR` IN ('+', '?', '0', '6', '7', 'C', 'F', 'I', 'K', 'L', 'P', 'Q', 'W', 'X', 'Y')
                  AND `ESTADO` IN ('NO COMPLETADO', 'PENDIENTE'))
            THEN `OT`
            ELSE NULL
        END
    ), 0) AS Total_CCOT
FROM `back_informe`
WHERE `TRABAJO_RR` <> 'DESCONEXIONES';