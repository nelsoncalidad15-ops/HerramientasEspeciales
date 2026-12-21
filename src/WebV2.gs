// Carga del registro original y del catálogo. No se consulta ni se crea la hoja histórica del plan.
function getWorkspaceV2(){
  const data=getAppData();
  data.sucursal=sucursalKitV4_();
  const kit=readKitV4_();
  data.catalog=kit.rows;data.catalogReady=kit.ready;
  return data;
}
