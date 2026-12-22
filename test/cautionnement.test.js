const test = require("node:test");
const assert = require("node:assert/strict");
const { Packer } = require("docx");
const JSZip = require("jszip");
const { buildCautionnement } = require("../cautionnement");

const params = { guarantor: "Jean Tremblay", tenant: "A. Roy", tenant2: "B. Roy", leaseDay: "1", leaseMonth: "août", leaseYear: "2026", maxRent: "1500" };
const xml = async (extra) => {
  const zip = await JSZip.loadAsync(await Packer.toBuffer(buildCautionnement({ ...params, ...extra })));
  return zip.file("word/document.xml").async("string");
};

test("French is the default and carries no English", async () => {
  const x = await xml({});
  assert.match(x, /CAUTIONNEMENT DU BAIL/);
  assert.doesNotMatch(x, /SURETYSHIP/);
});
test("English always comes after the French version, with the express choice", async () => {
  const x = await xml({ lang: "en" });
  assert.ok(x.indexOf("CAUTIONNEMENT DU BAIL") > -1);
  assert.ok(x.indexOf("LEASE GUARANTEE (SURETYSHIP)") > x.indexOf("CAUTIONNEMENT DU BAIL"));
  assert.match(x, /given the French version of this guarantee before signing/);
  assert.match(x, /August 1, 2026/);
  assert.match(x, /A\. Roy and B\. Roy/);
});
