/* Afspraken uit het datamodel (kennisdocument fase 1, hoofdstuk 10; lifetracker.xlsx fase 2).
 * Alleen namen die in het model vastliggen. Al het andere leest de app uit het bestand zelf. */
window.LT_MODEL = {
  schemaVersie: 1,                       // tbl_instelling.sleutel = schema_versie
  instelling: { tabel: 'tbl_instelling', sleutel: 'sleutel', waarde: 'waarde' },
  checkin: { tabel: 'tbl_dag_log' },     // dagelijkse invoer ('s avonds)
  gewoontes: {                           // dagelijks: status per actieve gewoonte
    tabel: 'tbl_gewoonte', id: 'gewoonte_id', naam: 'naam', actief: 'actief', actiefWaarde: 'ja',
    log: 'tbl_gewoonte_log', logDatum: 'datum', logId: 'gewoonte_id', logStatus: 'status',
  },
  auditKolom: 'ingevoerd_op',
  batterijKolom: 'energie',             // 'batterij' in de UI (kennisdocument 2.2)            // datum en tijd van invoer; app vult dit zelf in
};
