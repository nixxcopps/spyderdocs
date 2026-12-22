const test = require("node:test");
const assert = require("node:assert");
const JSZip = require("jszip");
const { Packer } = require("docx");
const { buildProcuration, isRealDate, missingForType } = require("../procuration");

test("a procuration needs a complete, real signing date", () => {
  assert.ok(isRealDate(1, "janvier", 2027));
  assert.ok(isRealDate(29, "février", 2028));
  assert.ok(!isRealDate(29, "février", 2027));
  assert.ok(!isRealDate("", "mars", 2027));
  assert.ok(!isRealDate(15, "", 2027));
});

const base = { tenant: "T", company: "Immeubles ABC", signatory: "Jean Roy", signatoryTitle: "Président", mandataire: "Nicola Coppola", day: 5, month: "mars", year: 2027 };
async function text(params) {
  const zip = await JSZip.loadAsync(await Packer.toBuffer(buildProcuration({ ...base, ...params })));
  return (await zip.file("word/document.xml").async("string")).replace(/<[^>]+>/g, "").replace(/&apos;/g, "'");
}
const lines = (t) => t.split("_________________________________").length - 1;

test("entries saved before company types existed give the inc. document", async () => {
  const old = await text({});
  assert.equal(await text({ companyType: "inc", partners: [], generalPartner: "" }), old);
  assert.match(old, /en qualité de président de la société/);
  assert.equal(lines(old), 2);
});
test("a SENC has a signature line for each partner", async () => {
  const t = await text({ companyType: "senc", partners: [{ name: "Ann Roy" }, { name: "9000 Québec inc.", signedBy: "Bo Lee" }, { name: "Cy Fox" }] });
  assert.equal(lines(t), 4); // three partners and the representative
  assert.match(t, /ANN ROY.*9000 QUÉBEC INC\.Associé, représenté par Bo Lee.*CY FOX/);
  assert.doesNotMatch(t, /président/i);
});
test("a SEC is signed for its general partner only", async () => {
  const t = await text({ companyType: "sec", generalPartner: "Gestion XYZ inc." });
  assert.equal(lines(t), 2);
  assert.match(t, /Agissant pour Gestion XYZ inc\., commandité/);
  assert.match(await text({ companyType: "sec", generalPartner: "Jean Roy" }), /en qualité de commandité/);
});
test("an enr. is signed by its owner personally", async () => {
  const t = await text({ companyType: "enr", company: "Les appartements Gété enr.", owner: "Ginette Tremblay" });
  assert.equal(lines(t), 2);
  assert.match(t, /Ginette Tremblay, faisant affaires sous le nom de Les appartements Gété enr\./);
  assert.doesNotMatch(t, /Société|société|président/);
  assert.match(missingForType({ companyType: "enr", company: "A" }), /owner/);
});
test("asks for the partners or the general partner", () => {
  assert.equal(missingForType({ companyType: "inc" }), null);
  assert.match(missingForType({ companyType: "senc", company: "A", partners: [{ name: "B" }] }), /every partner/);
  assert.match(missingForType({ companyType: "sec", company: "A", signatory: "C" }), /general partner/);
  assert.equal(missingForType({ companyType: "sec", company: "A", signatory: "C", generalPartner: "D" }), null);
});
