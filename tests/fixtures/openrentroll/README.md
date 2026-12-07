# OpenRentRoll test files

Seven synthetic rent rolls and their expected results, brought over from OpenRentRoll (an earlier TypeScript prototype of this project, Apache-2.0). The properties are made up and there are no tenant names.

The `.expected.json` files were written from the spec in OpenRentRoll's fixture generator, not by running either parser. They are a second, independent set of answers next to `tests/fixtures/pms/`. `tests/test_openrentroll_fixtures.py` checks our parser against them.

What they cover: a cover page before the rent roll sheet, floorplan subtotal rows, future and applicant rows under an occupied unit, a month-to-month lease end, merged headers, charge columns (pet, parking, trash, RUBS) that aren't rent, a HAP column, and a CSV.
