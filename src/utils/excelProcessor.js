import * as XLSX from 'xlsx';
import { PROPERTY_SEGMENTS } from './constants';

export const processExcelFile = (file) => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const jsonData = XLSX.utils.sheet_to_json(ws);

        const summary = {};
        const years = [];

        jsonData.forEach(row => {
          const launchDate = row['Launch Date'];
          if (!launchDate) return;
          
          const date = new Date(launchDate);
          const year = date.getFullYear();
          if (isNaN(year)) return;

          if (!summary[year]) {
            summary[year] = {
              year,
              projects: { Affordable: 0, Mid: 0, Luxury: 0, Total: 0 },
              units: { Affordable: 0, Mid: 0, Luxury: 0, Total: 0 },
              bhk: { '1 BHK': 0, '2 BHK': 0, '3 BHK': 0, '4 / (+) BHK': 0, Total: 0 },
              sold: { Numbers: 0, Percentages: 0 }
            };
            years.push(year);
          }

          const s = summary[year];
          const segment = row['PropertySegment'];

          if (PROPERTY_SEGMENTS.includes(segment)) {
            s.projects[segment]++;
            s.projects.Total++;
            const launchedUnits = parseFloat(row['Launched Units']) || 0;
            s.units[segment] += launchedUnits;
            s.units.Total += launchedUnits;
          }

          const bhk1 = parseFloat(row['1 BHK']) || 0;
          const bhk2 = parseFloat(row['2 BHK']) || 0;
          const bhk3 = parseFloat(row['3 BHK']) || 0;
          const bhk4plus = (parseFloat(row['4 BHK']) || 0) + (parseFloat(row['5 BHK']) || 0) + (parseFloat(row['6 BHK']) || 0);

          s.bhk['1 BHK'] += bhk1;
          s.bhk['2 BHK'] += bhk2;
          s.bhk['3 BHK'] += bhk3;
          s.bhk['4 / (+) BHK'] += bhk4plus;
          s.bhk.Total += (bhk1 + bhk2 + bhk3 + bhk4plus);
          s.sold.Numbers += (parseFloat(row['AbsorbedUnits']) || 0);
        });

        const sortedYears = years.sort((a, b) => a - b);
        const rows = [];
        const grandTotal = {
          year: 'Total',
          projects: { Affordable: 0, Mid: 0, Luxury: 0, Total: 0 },
          units: { Affordable: 0, Mid: 0, Luxury: 0, Total: 0 },
          bhk: { '1 BHK': 0, '2 BHK': 0, '3 BHK': 0, '4 / (+) BHK': 0, Total: 0 },
          sold: { Numbers: 0, Percentages: 0 }
        };

        sortedYears.forEach(y => {
          const s = summary[y];
          s.sold.Percentages = s.units.Total > 0 ? (s.sold.Numbers / s.units.Total) : 0;
          rows.push(s);
          PROPERTY_SEGMENTS.forEach(seg => {
            grandTotal.projects[seg] += s.projects[seg];
            grandTotal.units[seg] += s.units[seg];
          });
          grandTotal.projects.Total += s.projects.Total;
          grandTotal.units.Total += s.units.Total;
          ['1 BHK', '2 BHK', '3 BHK', '4 / (+) BHK', 'Total'].forEach(b => {
            grandTotal.bhk[b] += s.bhk[b];
          });
          grandTotal.sold.Numbers += s.sold.Numbers;
        });

        grandTotal.sold.Percentages = grandTotal.units.Total > 0 ? (grandTotal.sold.Numbers / grandTotal.units.Total) : 0;
        rows.push(grandTotal);
        resolve(rows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = reject;
    reader.readAsBinaryString(file);
  });
};
