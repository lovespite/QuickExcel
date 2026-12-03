export async function main(workbook: QuickExcel.Workbook | null, host: QuickExcel.Host): Promise<void> {
  const dir = await host.fs.getScopeDirectory();
  const output = await dir.mkdir("output");
  const file = await output.createFile("out.xlsx");

  const wb = new Workbook();
  wb.createWorksheet("sheet1").getCell("A1").setValue("123");
  await wb.saveAs(file);
}
