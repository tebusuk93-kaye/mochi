"use client";
import { NeedWorkbook } from "@/components/NeedWorkbook";
import { RecordTable } from "@/components/RecordTable";
export default function Page() {
  return (
    <NeedWorkbook>
      <h1>Recipes and Ingredients</h1>
      <p className="lede">Materials, recipes, versions and batch composition. Calculated name columns stay in Excel and are not edited here.</p>
      <RecordTable sheet="Ingredients Master" title="Ingredients" />
      <RecordTable sheet="Unit Conversion Master" title="Unit conversions" />
      <RecordTable sheet="Recipe Master" title="Recipes" />
      <RecordTable sheet="Recipe Version Register" title="Recipe versions" />
      <RecordTable sheet="Recipe Composition" title="Recipe composition" />
    </NeedWorkbook>
  );
}
