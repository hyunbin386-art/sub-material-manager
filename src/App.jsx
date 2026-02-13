
import { createClient } from "@supabase/supabase-js";

const supabase = createClient(
  "https://fifmpjwooqmwkydgmijl.supabase.co",
  "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZpZm1wandvb3Ftd2t5ZGdtaWpsIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzA5MjM2MzIsImV4cCI6MjA4NjQ5OTYzMn0.elMN9bfBHeyVFWg9kKNLaV8Rr_7-82cp8XeAy8ZjAoY"
);


import { useEffect, useState, useMemo } from "react";
import * as XLSX from "xlsx";


const nf = new Intl.NumberFormat("ko-KR");

export default function App() {



  /* ================= 페이지 ================= */
  const [page, setPage] = useState("main");
  const [filterDate, setFilterDate] = useState("");

 /* 🔥 체크박스 상태 */
  const [selectedOrderIds, setSelectedOrderIds] = useState([]);

  
  /* 🔥 체크박스 토글 함수 */
  const toggleOrderSelection = (id) => {
    setSelectedOrderIds(prev =>
      prev.includes(id)
        ? prev.filter(v => v !== id)
        : [...prev, id]
    );
  };

  /* 🔥 사용량 체크박스 상태 */
const [selectedUsageIds, setSelectedUsageIds] = useState([]);

/* 🔥 사용량 체크박스 상태 */

const toggleUsageSelection = (id) => {
  setSelectedUsageIds(prev =>
    prev.includes(id)
      ? prev.filter(v => v !== id)
      : [...prev, id]
  );
};

  const [orders, setOrders] = useState([]);


  const [draftOrders, setDraftOrders] = useState([]);

  /* ================= 데이터 ================= */

 const categoryOptions = ["박스", "완충재", "테이프", "라벨"];
 const category2Options = ["극소","소", "중", "대","키보드","기타"];
 const unitOptions = ["EA", "BOX"];
 const vendorOptions = ["태림포장", "(주)성훈에어팩","씨제이프레시웨이","MRO","한제피앤에스","(주)동양엘앤피","성일화학"];
 const boxCodeOptions = ["A12", "A15","A18","B11","B12","B15","C12","D11","E11", "F01","F02","F03","설비용 테이프", "핸디테이프","벌집","에어버블","감열무지","에어셀(샘표)"];


 /* ================= 자동 저장 ================= */

/*useEffect(() => {
  if (!materials) return; // 초기 로딩 전 차단

  const save = async () => {
    try {
      await supabase.from("shared_data").upsert({
        id: 1,
        materials,
        orders,
        logs,
        snapshots: stockSnapshots,
        budget,
        total_budget: totalBudgetInput
      });
    } catch (err) {
      console.error(err);
    }
  };

  save();
}, [materials, orders, logs, stockSnapshots, budget, totalBudgetInput]);

 /* ================= xlsx 다운로드 ================= */


const downloadUsageXLSX = () => {

  const data = logs
    .filter(l => l.ea < 0)
    .map(l => {

      const material = materials.find(m => m.id === l.materialId);

      return {
        일자: l.date,
        박스코드: material?.boxCode || "",
        품목명: material?.name || "",
        수량: Math.abs(l.ea)
      };
    });

  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();

  
  XLSX.utils.book_append_sheet(workbook, worksheet, "사용량");

  XLSX.writeFile(workbook, "사용량_일자별_raw.xlsx");
};

const downloadOrderXLSX = () => {

  const header = [
    "발주일",
    "납기요청일",
    "업체",
    "박스코드",
    "품목명",
    "단가",
    "요청수량",
    "납품수량",
    "발주금액",
    "납품금액"
  ];

  const rows = orders.map(o => ([
    o.requestDate || "",
    o.deliveryDate || "",
    o.vendor || "",
    o.boxCode || "",
    o.itemName || "",
    Number(o.price) || 0,        // 단가
    Number(o.requestQty) || 0,   // 요청수량
    Number(o.receivedQty) || 0,
    Number(o.orderAmount) || 0,
    Number(o.deliveryAmount) || 0
  ]));


  const worksheet = XLSX.utils.aoa_to_sheet([header, ...rows]);

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "발주내역");

  XLSX.writeFile(workbook, "발주내역_raw.xlsx");
};

const [logs, setLogs] = useState([]);


const filteredUsageLogs = useMemo(() => {
  let data = logs.filter(l => l.ea < 0);

  if (filterDate) {
    data = data.filter(l => l.date === filterDate);
  }

  return data.sort(
    (a, b) => new Date(a.date) - new Date(b.date)
  );
}, [logs, filterDate]);

const isAllSelected =
  filteredUsageLogs.length > 0 &&
  filteredUsageLogs.every(log =>
    selectedUsageIds.includes(log.id)
  );

const toggleSelectAllUsage = () => {
  if (isAllSelected) {
    setSelectedUsageIds([]);
  } else {
    setSelectedUsageIds(
      filteredUsageLogs.map(log => log.id)
    );
  }
};

const [materials, setMaterials] = useState([]);




  //체크박스 삭제//
const deleteSelectedOrders = () => {

  if (selectedOrderIds.length === 0) {
    alert("삭제할 항목을 체크하세요.");
    return;
  }

  if (!window.confirm(`${selectedOrderIds.length}건을 삭제하시겠습니까?`)) {
    return;
  }

  setOrders(prev =>
    prev.filter(o => !selectedOrderIds.includes(o.id))
  );

  setSelectedOrderIds([]);

  alert("선택 항목 삭제 완료");
};


  const [totalBudgetInput, setTotalBudgetInput] = useState(0);



const formatNumber = (value) => {
  if (!value) return "";
  return Number(value).toLocaleString("ko-KR");
};

const unformatNumber = (value) => {
  return value.replace(/,/g, "");
};

  const [budget, setBudget] = useState({});


  const downloadUsageLogs = () => {

  const headers = ["일자", "박스코드", "품목명", "수량"];

  const rows = logs
    .filter(l => l.ea < 0)
    .map(l => {

      const material = materials.find(m => m.id === l.materialId);

      return [
        l.date,
        material?.boxCode || "",
        material?.name || "",
        Math.abs(l.ea)
      ];
    });

  const csvContent =
    [headers, ...rows]
      .map(e => e.join(","))
      .join("\n");

  const blob = new Blob(
    ["\uFEFF" + csvContent],
    { type: "text/csv;charset=utf-8;" }
  );

  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "사용량_일자별_raw.csv";
  link.click();
};


/* 🔽 🔽 🔽 여기 바로 아래 추가 */

useEffect(() => {
  const load = async () => {
    const { data, error } = await supabase
      .from("shared_data")
      .select("*")
      .eq("id", 1)
      .single();

    if (error) {
      console.error(error);
      return;
    }

    if (data) {
      setMaterials(data.materials || []);
      setOrders(data.orders || []);
      setLogs(data.logs || []);
      setStockSnapshots(data.snapshots || []);
      setBudget(data.budget || {});
    }
  };

  load();
}, []);

  /* 🔹 재고 스냅샷 추가 */
  const [stockSnapshots, setStockSnapshots] = useState([]);
  

  const [usagePaste, setUsagePaste] = useState("");
  const [usageDate, setUsageDate] = useState(
    new Date().toISOString().slice(0,10)
  );

  const [orderPaste, setOrderPaste] = useState("");

  const [stockDate, setStockDate] = useState(
    new Date().toISOString().slice(0,10)
  );

  const [leadTime, setLeadTime] = useState(3);
  const [safetyDays, setSafetyDays] = useState(2);

  const [avgWindow, setavgWindow] = useState(7);
  const [forecastDays, setForecastDays] = useState(7);

  const totalSummary = useMemo(() => {
  const totalBudget = Number(totalBudgetInput) || 0;

  const totalOrder = orders
    .reduce((s, o) => s + (Number(o.orderAmount) || 0), 0);

  const totalDelivery = orders
    .reduce((s, o) => s + (Number(o.deliveryAmount) || 0), 0);

  return {
    totalBudget,
    totalOrder,
    totalDelivery,
    remain: totalBudget - totalOrder
  };
}, [orders, totalBudgetInput]);

  const vendorSummary = useMemo(() => {
    
  return Object.values(
    orders.reduce((acc, o) => {

      const vendor = o.vendor || "미지정";

      if (!acc[vendor]) {
        acc[vendor] = {
          vendor,
          orderAmount: 0,
          deliveryAmount: 0,
          budget: budget[vendor] || 0
        };
      }

      acc[vendor].orderAmount += Number(o.orderAmount) || 0;
      acc[vendor].deliveryAmount += Number(o.deliveryAmount) || 0;
      acc[vendor].budget = budget[vendor] || 0;

      return acc;

    }, {})
  );

}, [orders, budget]);




  /* ================= 재고 계산 ================= */

  const stockEa = (id)=>{

    const snapshots = stockSnapshots
      .filter(s=>s.materialId===id)
      .sort((a,b)=>new Date(b.date)-new Date(a.date));

    const latest = snapshots[0];

    if(latest){
      const movement = logs
        .filter(l=>
          l.materialId===id &&
          new Date(l.date) > new Date(latest.date)
        )
        .reduce((s,l)=>s+l.ea,0);

      return latest.stock + movement;
    }

    return logs
      .filter(l=>l.materialId===id)
      .reduce((s,l)=>s+l.ea,0);
  };

  const avgDailyEa=(id)=>{
    const cutoff=new Date();
    cutoff.setDate(cutoff.getDate()-avgWindow+1);

    const recent=logs.filter(l=>
      l.materialId===id &&
      l.ea<0 &&
      new Date(l.date)>=cutoff
    );

    if(!recent.length) return 0;

    const days=new Set(recent.map(l=>l.date)).size;
    const total=recent.reduce((s,l)=>s+Math.abs(l.ea),0);

    return total/days;
  };

  const forecastStock=id=>
    stockEa(id)-avgDailyEa(id)*forecastDays;

const recommendOrderPlt = (m) => {

  const avg = avgDailyEa(m.id);
  const current = stockEa(m.id);

  const targetStock = avg * (leadTime + safetyDays);

  const shortage = targetStock - current;

  if (shortage <= 0) return 0;

  return Math.ceil(shortage / (Number(m.pltEa) || 1));
};


  /* ================= 사용량 입력 ================= */

const handleUsagePaste = () => {

  
  if (!usagePaste.trim()) {
    alert("붙여넣을 데이터가 없습니다.");
    return;
  }

  const rows = usagePaste.trim().split(/\r?\n/);

  const newLogs = [];
  const failedRows = [];
  let totalQty = 0;

  rows.forEach((row, index) => {

    const parts = row.split(/\t|\s+/);

    if (parts.length < 2) {
      failedRows.push(`라인 ${index + 1}: 형식 오류`);
      return;
    }

    const code = parts[0].trim();
    const qty = Number(String(parts[1]).replace(/,/g,""));

    const material = materials.find(
      m => String(m.boxCode) === String(code)
    );

    if (!material) {
      failedRows.push(`라인 ${index + 1}: 코드 없음 (${code})`);
      return;
    }

    if (isNaN(qty) || qty <= 0) {
      failedRows.push(`라인 ${index + 1}: 수량 오류 (${parts[1]})`);
      return;
    }

    totalQty += qty;

    newLogs.push({
      id: Date.now() + Math.random(),
      materialId: material.id,
      ea: -qty,
      date: usageDate
    });

  });

  if (newLogs.length > 0) {
    setLogs(prev => [...prev, ...newLogs]);
  }

  // 🔥 결과 메시지
  let message = `총 ${rows.length}건 중\n`;
  message += `✔ 성공: ${newLogs.length}건\n`;
  message += `❌ 실패: ${failedRows.length}건\n`;
  message += `📦 총 사용수량: ${nf.format(totalQty)} EA`;

  if (failedRows.length > 0) {
    message += "\n\n[실패 목록]\n" + failedRows.slice(0,10).join("\n");
    if (failedRows.length > 10) {
      message += "\n... 외 추가 오류 존재";
    }
  }

  alert(message);

  setUsagePaste("");
};

//날짜 선택하고 데이터 삭제하기//
const deleteUsageByDate = () => {

  if (!usageDate) {
    alert("삭제할 날짜를 선택하세요.");
    return;
  }

  const targetLogs = logs.filter(
    l => l.ea < 0 && l.date === usageDate
  );

  if (targetLogs.length === 0) {
    alert("해당 날짜에 삭제할 데이터가 없습니다.");
    return;
  }

  if (!window.confirm(`${usageDate} 사용량 ${targetLogs.length}건을 삭제하시겠습니까?`)) {
    return;
  }

  setLogs(prev =>
    prev.filter(l => !(l.ea < 0 && l.date === usageDate))
  );

  alert("삭제 완료되었습니다.");
};

const deleteSelectedUsage = () => {

  if (selectedUsageIds.length === 0) {
    alert("삭제할 항목을 체크하세요.");
    return;
  }

  if (!window.confirm(`${selectedUsageIds.length}건 삭제하시겠습니까?`)) {
    return;
  }

  setLogs(prev =>
    prev.filter(l => !selectedUsageIds.includes(l.id))
  );

  setSelectedUsageIds([]);

  alert("선택 삭제 완료");
};




  /* ================= 재고 입력 ================= */

const saveStock = (materialId, value) => {

  const inputPlt = Number(String(value).replace(/,/g,"")) || 0;

  const material = materials.find(m => m.id === materialId);

  if (!material) return;

  const pltEa = Number(material.pltEa) || 0;

  // 🔥 PLT × PLT당 EA = 실제 재고 EA
  const calculatedStock = inputPlt * pltEa;

  const newSnapshot = {
    id: Date.now() + Math.random(),
    materialId,
    date: stockDate,
    stock: calculatedStock
  };

  setStockSnapshots(prev => [
    ...prev.filter(s =>
      !(s.materialId === materialId && s.date === stockDate)
    ),
    newSnapshot
  ]);
};

  /* ================= 발주 수정 ================= */



const updateOrder = (id, field, value) => {

  const updated = draftOrders.map(o => {

    if (o.id !== id) return o;

    const newRow = { ...o, [field]: value };

    // 🔥 박스코드 선택 시 자동 세팅
    if (field === "boxCode") {

      const material = materials.find(
        m => String(m.boxCode) === String(value)
      );

      if (material) {
        newRow.itemCode = material.code || "";
        newRow.itemName = material.name || "";
        newRow.price = material.price || 0;
        newRow.vendor = material.vendor || "";
      }
    }

    const price = Number(newRow.price) || 0;
    const req = Number(newRow.requestQty) || 0;
    const rec = Number(newRow.receivedQty) || 0;

    newRow.orderAmount = req * price;
    newRow.deliveryAmount = rec * price;

    return newRow;
  });

  setDraftOrders(updated);
};

/* 🔥 여기 추가 */
const updateRawOrder = (id, field, value) => {

  const updated = orders.map(o => {

    if (o.id !== id) return o;

    const newRow = { ...o, [field]: value };

    const price = Number(newRow.price) || 0;
    const req = Number(newRow.requestQty) || 0;
    const rec = Number(newRow.receivedQty) || 0;

    newRow.orderAmount = req * price;
    newRow.deliveryAmount = rec * price;

    return newRow;
  });

  setOrders(updated);
};



  /* ================= 마스터 ================= */

  if(page==="master"){
    return(
      <div style={{padding:20}}>
        <h2>📦 품목 마스터</h2>
        <button onClick={()=>setPage("main")}>← 메인</button>

        <button
          onClick={()=>setMaterials([
            ...materials,
            {
              id:Date.now(),
              vendor:"",
              code:"",
              boxCode:"",
              name:"",
              category:"",
              category2:"",
              unit:"EA",
              pltEa:0,
              price:0
            }
          ])}
          style={{marginLeft:10}}
        >
          행 추가
        </button>

        
  

        <table border="1" cellPadding="6" style={{width:"100%",marginTop:15}}>
          <thead>
            <tr>
              <th>업체</th>
              <th>품목코드</th>
              <th>박스코드</th>
              <th>품목명</th>
              <th>카테고리</th>
              <th>카테고리2</th>
              <th>단위</th>
              <th>PLT당 EA</th>
              <th>단가</th>
            </tr>
          </thead>
          <tbody>
            {materials.map(m=>(
              <tr key={m.id}>
                {["vendor","code","boxCode","name","category","category2","unit","pltEa","price"]
                  .map(field=>(
                  <td key={field}>
{field === "vendor" ? (

  <select
    value={m.vendor || ""}
    onChange={e =>
      setMaterials(materials.map(row =>
        row.id === m.id
          ? { ...row, vendor: e.target.value }
          : row
      ))
    }
  >
    <option value="">선택</option>
    {vendorOptions.map(opt => (
      <option key={opt} value={opt}>{opt}</option>
    ))}
  </select>
) : field === "boxCode" ? (

  <select
    value={m.boxCode || ""}
    onChange={e => {

      const selectedBox = e.target.value;

      const selectedMaterial = materials.find(
        mat => mat.boxCode === selectedBox
      );

      setMaterials(materials.map(row => {

        if (row.id !== m.id) return row;

        if (!selectedMaterial) {
          return { ...row, boxCode: selectedBox };
        }

        return {
          ...row,
          boxCode: selectedBox,   // ✔ 여기만 남겨야 함
          code: selectedMaterial.code,
          name: selectedMaterial.name,
          price: selectedMaterial.price,
          vendor: selectedMaterial.vendor
        };

      }));

    }}
  >
    <option value="">선택</option>
    {materials.map(m => (
  <option key={m.id} value={m.boxCode}>
    {m.boxCode}
  </option>
))}

  </select>




) : field === "category" ? (
  <select
    value={m.category || ""}
    onChange={e =>
      setMaterials(materials.map(row =>
        row.id === m.id
          ? { ...row, category: e.target.value }
          : row
      ))
    }
  >
    <option value="">선택</option>
    {categoryOptions.map(opt => (
      <option key={opt} value={opt}>{opt}</option>
    ))}
  </select>

) : field === "category2" ? (
  <select
    value={m.category2 || ""}
    onChange={e =>
      setMaterials(materials.map(row =>
        row.id === m.id
          ? { ...row, category2: e.target.value }
          : row
      ))
    }
  >
    <option value="">선택</option>
    {category2Options.map(opt => (
      <option key={opt} value={opt}>{opt}</option>
    ))}
  </select>

) : field === "unit" ? (
  <select
    value={m.unit || ""}
    onChange={e =>
      setMaterials(materials.map(row =>
        row.id === m.id
          ? { ...row, unit: e.target.value }
          : row
      ))
    }
  >
    <option value="">선택</option>
    {unitOptions.map(opt => (
      <option key={opt} value={opt}>{opt}</option>
    ))}
  </select>

) : (
  <input
    value={m[field] || ""}
    onChange={e =>
      setMaterials(materials.map(row =>
        row.id === m.id
          ? { ...row, [field]: e.target.value }
          : row
      ))
    }
  />
)}


                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  }




  
  /* ================= 사용량 입력 ================= */
if(page==="usageInput"){
  return(
    <div style={{padding:20}}>
      <h2>📥 사용량 입력</h2>
      <button onClick={()=>setPage("main")}>← 메인</button>

      <input
        type="date"
        value={usageDate}
        onChange={e=>setUsageDate(e.target.value)}
      />

      <textarea
        rows={8}
        style={{width:"100%",marginTop:10}}
        value={usagePaste}
        onChange={e=>setUsagePaste(e.target.value)}
      />

      <button onClick={handleUsagePaste} style={{marginTop:10}}>
        적용
      </button>

      <button
        onClick={downloadUsageXLSX}
        style={{ marginTop: 10, marginLeft: 10 }}
      >
        📥 사용량 엑셀 다운로드
      </button>

<button
  onClick={deleteUsageByDate}
  style={{ marginTop: 10, marginLeft: 10, background: "#ff4d4f", color: "white" }}
>
  🗑 선택 날짜 삭제
</button>

<button
  onClick={deleteSelectedUsage}
  style={{ marginTop: 10, background: "#ff4d4f", color: "white" }}
>
  🗑 선택 삭제
</button>

      <h3 style={{ marginTop: 30 }}>📋 일자별 사용 내역</h3>

      <table
        border="1"
        cellPadding="6"
        style={{ width: "100%", marginTop: 10 }}
      >
        <thead>
          <tr>
            <th> <input
    type="checkbox"
    checked={isAllSelected}
    onChange={toggleSelectAllUsage}
  /></th>
            <th>일자</th>
            <th>박스코드</th>
            <th>품목명</th>
            <th>수량</th>
          </tr>
        </thead>
        <tbody>
          {filteredUsageLogs.map(log => {

            const material = materials.find(
              m => m.id === log.materialId
            );

           return (
  <tr key={log.id}>
    <td style={{ textAlign: "center" }}>
    <input
      type="checkbox"
      checked={selectedUsageIds.includes(log.id)}
      onChange={() => toggleUsageSelection(log.id)}
    />
  </td>
    <td style={{ textAlign: "center" }}>
      {log.date}
    </td>

    <td style={{ textAlign: "center" }}>
      {material?.boxCode || ""}
    </td>

    <td style={{ textAlign: "center" }}>
      {material?.name || ""}
    </td>
   
    <td style={{ textAlign: "center" }}>
      {nf.format(Math.abs(log.ea))}
    </td>
  </tr>
);

          })}
        </tbody>
      </table>

    </div>
  );
}


  /* ================= 발주관리 ================= */

if(page==="order"){
  return(
    <div style={{padding:20}}>

      <h2>📦 발주관리</h2>
      <button onClick={()=>setPage("main")}>← 메인</button>

      {/* ===== 상단 버튼 영역 ===== */}
      <div style={{marginTop:10}}>

        <button
          onClick={() =>
            setDraftOrders([
              ...draftOrders,
              {
                id: Date.now(),
                requestDate: "",
                deliveryDate: "",
                vendor: "",
                orderNo: "",
                itemCode: "",
                boxCode: "",
                itemName: "",
                price: 0,
                requestQty: 0,
                receivedQty: 0,
                orderAmount: 0,
                deliveryAmount: 0,
                note: "",
              },
            ])
          }
        >
          행 추가
        </button>

        <button
          onClick={() => {

            if (draftOrders.length === 0) {
              alert("저장할 발주가 없습니다.");
              return;
            }

            setOrders(prev => [...prev, ...draftOrders]);
            setDraftOrders([]);
            alert("저장 완료되었습니다.");
          }}
          style={{ marginLeft: 10, background:"#1890ff", color:"white" }}
        >
          💾 저장
        </button>

        <button
  onClick={deleteSelectedOrders}
  style={{ marginLeft: 10, background:"#ff4d4f", color:"white" }}
>
  🗑 선택 삭제
</button>
<button
  onClick={downloadOrderXLSX}
  style={{ marginLeft: 10 }}
>
  📥 발주내역 다운로드
</button>
       
      </div>

      {/* ===== 입력 영역 (Draft) ===== */}
      <h3 style={{marginTop:20}}>📝 입력중 발주</h3>

      <table border="1" cellPadding="4" style={{width:"100%"}}>
        <thead>
          <tr>
            <th>발주일</th>
            <th>납품요청일</th>
            <th>업체</th>
            <th>발주번호</th>
            <th>박스코드</th>
            <th>품목명</th>
            <th>단가</th>
            <th>요청수량</th>
            <th>입고수량</th>
            <th>발주금액</th>
            <th>납품금액</th>
          </tr>
        </thead>

        <tbody>
          {draftOrders.map(o=>(
            <tr key={o.id}>

              <td><input type="date" value={o.requestDate} onChange={e=>updateOrder(o.id,"requestDate",e.target.value)} /></td>
              <td><input type="date" value={o.deliveryDate} onChange={e=>updateOrder(o.id,"deliveryDate",e.target.value)} /></td>
              <td><input value={o.vendor} onChange={e=>updateOrder(o.id,"vendor",e.target.value)} /></td>
              <td><input value={o.orderNo} onChange={e=>updateOrder(o.id,"orderNo",e.target.value)} /></td>

              <td>
                <select
                  value={o.boxCode}
                  onChange={e=>updateOrder(o.id,"boxCode",e.target.value)}
                >
                  <option value="">선택</option>
                  {materials.map(m=>(
                    <option key={m.id} value={m.boxCode}>{m.boxCode}</option>
                  ))}
                </select>
              </td>

              <td>{o.itemName}</td>
              <td align="right">{nf.format(o.price)}</td>
              <td><input type="number" value={o.requestQty} onChange={e=>updateOrder(o.id,"requestQty",e.target.value)} /></td>
              <td><input type="number" value={o.receivedQty} onChange={e=>updateOrder(o.id,"receivedQty",e.target.value)} /></td>
              <td align="right">{nf.format(o.orderAmount)}</td>
              <td align="right">{nf.format(o.deliveryAmount)}</td>

            </tr>
          ))}
        </tbody>
      </table>

        {/* ================= RAW 누적 테이블 ================= */}
<h3 style={{ marginTop: 40 }}>📋 RAW 누적 발주내역</h3>

<table border="1" cellPadding="6" style={{ width: "100%", marginTop: 10 }}>
  <thead>
    <tr>
      <th>◈</th>
      <th>발주일</th>
      <th>납품요청일</th>
      <th>업체</th>
      <th>발주번호</th>
      <th>박스코드</th>
      <th>품목명</th>
      <th>단가</th>
      <th>요청수량</th>
      <th>입고수량</th>
      <th>발주금액</th>
      <th>납품금액</th>
    </tr>
  </thead>

<tbody>
  {orders.map(o => (
    <tr key={o.id}>

      <td style={{ textAlign: "center" }}>
        <input
          type="checkbox"
          checked={selectedOrderIds.includes(o.id)}
          onChange={() => toggleOrderSelection(o.id)}
        />
      </td>

      <td style={{ textAlign: "center" }}>{o.requestDate}</td>
      <td style={{ textAlign: "center" }}>{o.deliveryDate}</td>
      <td style={{ textAlign: "center" }}>{o.vendor}</td>
      <td style={{ textAlign: "center" }}>{o.orderNo}</td>
      <td style={{ textAlign: "center" }}>{o.boxCode}</td>
      <td style={{ textAlign: "center" }}>{o.itemName}</td>

      <td style={{ textAlign: "right" }}>{nf.format(o.price)}</td>
      <td style={{ textAlign: "right" }}>{nf.format(o.requestQty)}</td>
      <td style={{ textAlign: "right" }}>
  <input
    type="number"
    value={o.receivedQty}
    onChange={(e) =>
      updateRawOrder(o.id, "receivedQty", e.target.value)
    }
    style={{ width: 80, textAlign: "right" }}
  />
</td>

      <td style={{ textAlign: "right" }}>{nf.format(o.orderAmount)}</td>
      <td style={{ textAlign: "right" }}>{nf.format(o.deliveryAmount)}</td>

    </tr>
  ))}
</tbody>

</table>

      </div>
    );
  }


/* ================= 재고 입력 ================= */

if(page==="stockInput"){
  return(
    <div style={{padding:20}}>
      <h2>📦 재고 입력</h2>

      <button onClick={()=>setPage("main")}>← 메인</button>

      <div style={{marginTop:15}}>
        <label>일자: </label>
        <input
          type="date"
          value={stockDate}
          onChange={e=>setStockDate(e.target.value)}
        />
      </div>

      <table
        border="1"
        cellPadding="6"
        style={{width:"100%",marginTop:20,borderCollapse:"collapse"}}
      >
        <thead>
          <tr>
            <th>박스코드</th>
            <th>재고수량</th>
          </tr>
        </thead>

        <tbody>
          {materials.map(m=>{

            const existing = stockSnapshots.find(s=>
              s.materialId===m.id &&
              s.date===stockDate
            );

            return(
              <tr key={m.id}>
                
                {/* 🔹 박스코드는 고정 */}
                <td>{m.boxCode}</td>

                {/* 🔹 수량만 입력 */}
                <td>
                  <input
  type="text"
  style={{ width: "120px", textAlign: "right" }}
  defaultValue={formatNumber(existing?.stock)}
  onBlur={(e)=>saveStock(m.id, unformatNumber(e.target.value))}
/>

                </td>

              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}


  /* ================= 대시보드 ================= */
return (
  <div style={{ padding: 20 }}>
    <h1> 📦여주B2C 부자재 관리</h1>

    <div style={{ marginBottom: 15 }}>
      <button onClick={() => setPage("master")}>마스터</button>
      <button onClick={() => setPage("usageInput")} style={{ marginLeft: 6 }}>
        사용량입력
      </button>
      <button onClick={() => setPage("order")} style={{ marginLeft: 6 }}>
        발주관리
      </button>
      <button onClick={() => setPage("stockInput")} style={{ marginLeft: 6 }}>
        재고 입력
      </button>

      
    </div>
{/* ✅ 여기 추가 */}
<div style={{ marginBottom: 20 }}>

  <label>
    리드타임:
    <input
      type="number"
      value={leadTime}
      onChange={e => setLeadTime(Number(e.target.value))}
      style={{ width: 60, marginLeft: 6, marginRight: 20 }}
    />
  </label>

  <label>
  안전재고일수:
  <input
    type="number"
    value={safetyDays}
    onChange={e => setSafetyDays(Number(e.target.value))}
    style={{ width: 60, marginLeft: 6 }}
  />
</label>

  <label>
    예측일수:
    <input
      type="number"
      value={forecastDays}
      onChange={e => setForecastDays(Number(e.target.value))}
      style={{ width: 60, marginLeft: 6 }}
    />
  </label>

</div>



    {/* 🔥 여기부터 레이아웃 변경 */}
      <div style={{ display: "flex", gap: 40, alignItems: "flex-start" }}>

      {/* ===== 왼쪽: 재고 테이블 ===== */}
      <div style={{ flex: 2 }}>
        <table border="1" cellPadding="6" style={{ width: "120%" }}>
          <thead>
            <tr>
              <th>품목코드</th>
              <th>박스코드</th>
              <th>품목명</th>
              <th>현재재고</th>
              <th>평균사용량</th>
              <th>{forecastDays}일 뒤 재고</th>
              <th>발주추천(PLT)</th>
            </tr>
          </thead>
          <tbody>
            {materials.map((m) => {
              const stock = stockEa(m.id);
              const avg = avgDailyEa(m.id);
              const forecast = forecastStock(m.id);
              const recommend = recommendOrderPlt(m);

              return (
                <tr key={m.id}>
                  <td>{m.code}</td>
                  <td>{m.boxCode}</td>
                  <td>{m.name}</td>
                  <td align="right">{nf.format(stock)}</td>
                  <td align="right">{nf.format(Math.round(avg))}</td>
                  <td align="right">{nf.format(Math.round(forecast))}</td>
                  <td align="right">{recommend > 0 ? recommend : "-"}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* ===== 오른쪽: 요약 영역 ===== */}
      <div style={{ flex: 1, marginLeft: 300 }}>


        {/* 전체 예산 요약 */}
        <h3>💰 전체 예산 요약</h3>
        <table border="1" cellPadding="6" style={{ width: "100%", marginBottom: 30 }}>
          <tbody>
            <tr>
              <td>총 예산</td>
              <td align="right">
              <input
  type="text"
   style={{ textAlign: "right" }}
  value={formatNumber(totalBudgetInput)}
  onChange={e =>
    setTotalBudgetInput(unformatNumber(e.target.value))
  }
/>

               </td>

            </tr>
            <tr>
              <td>총 발주금액</td>
              <td align="right">{nf.format(totalSummary.totalOrder)}</td>
            </tr>
            <tr>
              <td>총 납품금액</td>
              <td align="right">{nf.format(totalSummary.totalDelivery)}</td>
            </tr>
            <tr>
              <td>잔여 사용 가능 금액</td>
              <td
                align="right"
                style={{
                  color: totalSummary.remain < 0 ? "red" : "black",
                  fontWeight: totalSummary.remain < 0 ? "bold" : "normal"
                }}
              >
                {nf.format(totalSummary.remain)}
              </td>
            </tr>
          </tbody>
        </table>

        {/* 업체별 요약 */}
        <h3>📊 업체별 금액 요약</h3>
        <table border="1" cellPadding="6" style={{ width: "100%" }}>
          <thead>
            <tr>
              <th>업체</th>
              <th>발주금액</th>
              <th>납품금액</th>
            </tr>
          </thead>
          <tbody>
            {vendorSummary.map((v) => (
              <tr key={v.vendor}>
                <td>{v.vendor}</td>
                <td align="right">{nf.format(v.orderAmount)}</td>
                <td align="right">{nf.format(v.deliveryAmount)}</td>
              </tr>
            ))}

            <tr style={{ background: "#f0f0f0", fontWeight: "bold" }}>
              <td>합계</td>
              <td align="right">
                {nf.format(vendorSummary.reduce((s, v) => s + v.orderAmount, 0))}
              </td>
              <td align="right">
                {nf.format(vendorSummary.reduce((s, v) => s + v.deliveryAmount, 0))}
              </td>
            </tr>
          </tbody>
        </table>

      </div>
    </div>
  </div>
);
}