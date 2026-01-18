import { useEffect } from "react";
import { getLineDataFromExcel } from "../data/lineDataFromExcel";
console.log("🚀 TestData component loaded");

const TestData = () => {
  useEffect(() => {
    getLineDataFromExcel().then((data) => {
      console.log("🎯 DATA IMPORTED IN COMPONENT:", data);
    });
  }, []);

  return <h2>Check the console 👀</h2>;
};

export default TestData;
