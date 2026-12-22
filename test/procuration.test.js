const test = require("node:test");
const assert = require("node:assert");
const { isRealDate } = require("../procuration");

test("a procuration needs a complete, real signing date", () => {
  assert.ok(isRealDate(1, "janvier", 2027));
  assert.ok(isRealDate(29, "février", 2028));
  assert.ok(!isRealDate(29, "février", 2027));
  assert.ok(!isRealDate("", "mars", 2027));
  assert.ok(!isRealDate(15, "", 2027));
});
