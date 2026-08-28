# Clover Excel Export Check
Use this project to review Clover Excel exports for configuration issues that an end user should correct.
This program will also provide a tree view of all 

## Required checks

1. **Tax configuration**
   * Confirm that exactly one tax rate is configured as the default.
   * Flag any export with no default tax rate or with more than one default tax rate.

2. **Items and modifiers**
   * Identify every item that is turned off (disabled or inactive).
   * Identify every modifier that is turned off (disabled or inactive).
   * Report these clearly so the end user can review and correct the errors.

3. **Check for Outrageous Price**
   * Check if the price of an item is out of range (More than 100 %) of an average price or negatively charged.
   * It is extremely low compare to other relative items. 

4. **Check for spelling or grammatical errors**
   * Check if for the item name or descriptions in details if there are any spelling or grammatical errors. 
   * Check for fields in item, categories, modifiers and modifier categories. 

5. **Give a graphical tree view where the category and item and modifiers are structures.**
   * Highest starting point is the category
   * Next is the item
   * Then modifiers
   * last is the modifier categories.
   * Give a tree graphical representations.
   * Also print the price for each items. 
   * When modifiers price are there it should be addition of all previous tree precedent.

## Reporting
* State which checks passed and which need attention.
* For each issue, include the affected item, modifier, or tax rate and the relevant status when available.
* Do not alter the source export; this project is for detecting and reporting configuration errors.

