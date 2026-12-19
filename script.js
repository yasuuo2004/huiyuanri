
/* =====================================
   1. 获取 HTML 元素
===================================== */

const calculateBtn = document.getElementById("calculateBtn");
const statusEl = document.getElementById("status");


/* =====================================
   2. 三种玩法配置

   divisor = 除数
   rate = 奖励比例
===================================== */

const configs = [

    {
        key: "start",
        label: "月初",

        divisor: 90,
        rate: 0.20,

        input: "fileStart",
        name: "nameStart"
    },

    {
        key: "middle",
        label: "月中",

        divisor: 60,
        rate: 0.15,

        input: "fileMiddle",
        name: "nameMiddle"
    },

    {
        key: "end",
        label: "月底",

        divisor: 30,
        rate: 0.10,

        input: "fileEnd",
        name: "nameEnd"
    }

];


/* =====================================
   3. 数据变量
===================================== */

let datasets = {
    start: [],
    middle: [],
    end: []
};

let results = [];

let currentPage = 1;

const pageSize = 50;


/* =====================================
   4. 金额格式
===================================== */

const fmt = n => Number(n || 0).toLocaleString(
    "zh-CN",
    {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
    }
);


/* =====================================
   5. 读取金额
===================================== */

function parseAmount(value) {

    if (
        value === null ||
        value === undefined ||
        String(value).trim() === ""
    ) {
        return null;
    }

    const number = Number(
        String(value).replace(/[,\s￥¥元]/g, "")
    );

    return Number.isFinite(number) ? number : null;

}


/* =====================================
   6. 上传及读取 Excel
===================================== */

function readFile(file, config) {

    if (!file) return;

    const ext = file.name.split(".").pop().toLowerCase();

    if (!["xlsx", "xls", "csv"].includes(ext)) {

        statusEl.textContent = "文件格式不支持，请上传 Excel 或 CSV。";

        return;
    }

    if (typeof XLSX === "undefined") {

        statusEl.textContent = "Excel 读取组件加载失败，请检查网络。";

        return;
    }

    document.getElementById(config.name).textContent =
        "正在读取：" + file.name;

    statusEl.textContent = "正在读取" + config.label + "文件...";

    calculateBtn.disabled = true;


    const reader = new FileReader();


    reader.onload = function(event) {

        try {

            let workbook;

            if (ext === "csv") {

                workbook = XLSX.read(
                    event.target.result,
                    { type: "string" }
                );

            } else {

                workbook = XLSX.read(
                    event.target.result,
                    { type: "array" }
                );

            }


            const sheet =
                workbook.Sheets[workbook.SheetNames[0]];


            const rows = XLSX.utils.sheet_to_json(
                sheet,
                {
                    header: 1,
                    defval: ""
                }
            );


            if (!rows.length) {

                throw Error("文件内容为空。");

            }


            /* 查找表头 */

            const headers = rows[0].map(
                value => String(value).trim()
            );


            const accountIndex = headers.findIndex(
                h => [
                    "会员帐号",
                    "会员账号",
                    "会员账户",
                    "账号",
                    "帐号",
                    "会员"
                ].includes(h)
            );


            const depositIndex = headers.findIndex(
                h => [
                    "充值金额",
                    "充值",
                    "存款金额",
                    "存款",
                    "金额"
                ].includes(h)
            );


            if (accountIndex < 0 || depositIndex < 0) {

                throw Error(
                    "第一行必须包含会员帐号和充值金额两列。"
                );

            }


            /* 读取会员资料 */

            const data = rows.slice(1).map(row => ({

                account: String(
                    row[accountIndex] ?? ""
                ).trim(),

                deposit: parseAmount(
                    row[depositIndex]
                )

            })).filter(item => {

                return item.account || item.deposit !== null;

            });


            if (!data.length) {

                throw Error("没有找到有效会员记录。");

            }


            /* 保存对应玩法的数据 */

            datasets[config.key] = data;


            document.getElementById(config.name).textContent =
                "✓ " + file.name +
                "（" + data.length.toLocaleString() + " 条）";


            calculateBtn.disabled = !configs.some(
                c => datasets[c.key].length > 0
            );


            statusEl.textContent =
                config.label + "文件读取成功，可以开始计算。";


        } catch (error) {

            datasets[config.key] = [];

            document.getElementById(config.name).textContent =
                "读取失败";

            calculateBtn.disabled = !configs.some(
                c => datasets[c.key].length > 0
            );

            statusEl.textContent =
                config.label + "读取失败：" + error.message;

        }

    };


    reader.onerror = function() {

        statusEl.textContent = "文件读取失败，请重新选择。";

    };


    if (ext === "csv") {

        reader.readAsText(file, "UTF-8");

    } else {

        reader.readAsArrayBuffer(file);

    }

}


/* =====================================
   7. 绑定三个上传按钮
===================================== */

configs.forEach(config => {

    document.getElementById(config.input)
        .addEventListener("change", event => {

            readFile(event.target.files[0], config);

        });

});


/* =====================================
   8. 开始计算

   月初 = 充值 / 90 * 20%
   月中 = 充值 / 60 * 15%
   月底 = 充值 / 30 * 10%
===================================== */

calculateBtn.addEventListener("click", function() {

    results = [];

    let skipped = 0;


    configs.forEach(config => {

        datasets[config.key].forEach(member => {

            if (!member.account || member.deposit === null) {

                skipped++;

                return;

            }


            /* 核心计算公式 */

            const reward =
                member.deposit /
                config.divisor *
                config.rate;


            results.push({

                period: config.label,

                account: member.account,

                deposit: member.deposit,

                divisor: config.divisor,

                rate: config.rate,

                reward: Math.round(
                    (reward + Number.EPSILON) * 100
                ) / 100

            });

        });

    });


    if (!results.length) {

        statusEl.textContent = "没有可计算的数据。";

        return;

    }


    /* 统计总金额 */

    const totalDeposit = results.reduce(
        (sum, item) => sum + item.deposit,
        0
    );


    const totalReward = results.reduce(
        (sum, item) => sum + item.reward,
        0
    );


    document.getElementById("countStat").textContent =
        results.length.toLocaleString("zh-CN");


    document.getElementById("depositStat").textContent =
        fmt(totalDeposit);


    document.getElementById("rewardStat").textContent =
        fmt(totalReward);


    /* 显示结果 */

    document.getElementById("resultPanel").hidden = false;

    document.getElementById("searchInput").value = "";

    currentPage = 1;

    render();


    statusEl.textContent =
        "计算完成：" +
        results.length.toLocaleString() +
        " 条记录。" +
        (skipped ? " 跳过 " + skipped + " 条无效记录。" : "");

});


/* =====================================
   9. 搜索会员
===================================== */

function filtered() {

    const keyword = document
        .getElementById("searchInput")
        .value.trim().toLowerCase();


    if (!keyword) return results;


    return results.filter(item => {

        return (
            item.account.toLowerCase().includes(keyword) ||
            item.period.includes(keyword)
        );

    });

}


/* =====================================
   10. 显示结果表格
===================================== */

function render() {

    const data = filtered();

    const totalPages = Math.max(
        1,
        Math.ceil(data.length / pageSize)
    );


    currentPage = Math.min(currentPage, totalPages);


    const start = (currentPage - 1) * pageSize;


    const body = document.getElementById("resultBody");

    body.innerHTML = "";


    data.slice(start, start + pageSize).forEach(item => {

        const tr = document.createElement("tr");


        const values = [

            item.period,

            item.account,

            fmt(item.deposit),

            fmt(item.reward)

        ];


        values.forEach((value, index) => {

            const td = document.createElement("td");

            td.textContent = value;


            if (index > 1) {

                td.classList.add("money");

            }


            if (index === 3) {

                td.classList.add("reward");

            }


            tr.appendChild(td);

        });


        body.appendChild(tr);

    });


    /* 没有搜索结果 */

    if (!data.length) {

        const tr = document.createElement("tr");

        const td = document.createElement("td");

        td.colSpan = 4;

        td.className = "empty";

        td.textContent = "没有找到匹配的会员帐号";


        tr.appendChild(td);

        body.appendChild(tr);

    }


    /* 分页信息 */

    document.getElementById("pageInfo").textContent =

        `显示 ${data.length ? start + 1 : 0}–${Math.min(
            start + pageSize,
            data.length
        )} 条，共 ${data.length.toLocaleString()} 条`;


    document.getElementById("prevBtn").disabled =
        currentPage <= 1;


    document.getElementById("nextBtn").disabled =
        currentPage >= totalPages;

}


/* =====================================
   11. 搜索和分页按钮
===================================== */

document.getElementById("searchInput")
    .addEventListener("input", function() {

        currentPage = 1;

        render();

    });


document.getElementById("prevBtn")
    .addEventListener("click", function() {

        currentPage--;

        render();

    });


document.getElementById("nextBtn")
    .addEventListener("click", function() {

        currentPage++;

        render();

    });


/* =====================================
   12. 下载 Excel 结果
===================================== */

document.getElementById("downloadBtn")
    .addEventListener("click", function() {

        if (!results.length) return;


        const rows = [

            [
                "玩法",
                "会员帐号",
                "充值金额",
                "除数",
                "奖励比例",
                "奖励"
            ],

            ...results.map(item => [

                item.period,

                item.account,

                item.deposit,

                item.divisor,

                item.rate,

                item.reward

            ])

        ];


        const worksheet = XLSX.utils.aoa_to_sheet(rows);


        worksheet["!cols"] = [

            { wch: 12 },
            { wch: 24 },
            { wch: 18 },
            { wch: 12 },
            { wch: 14 },
            { wch: 18 }

        ];


        const workbook = XLSX.utils.book_new();


        XLSX.utils.book_append_sheet(
            workbook,
            worksheet,
            "奖励计算结果"
        );


        XLSX.writeFile(
            workbook,
            "会员充值奖励计算结果.xlsx"
        );

    });


/* =====================================
   13. 清空及重新上传
===================================== */

document.getElementById("resetBtn")
    .addEventListener("click", function() {

        datasets = {

            start: [],
            middle: [],
            end: []

        };


        results = [];


        configs.forEach(config => {

            document.getElementById(config.input).value = "";

            document.getElementById(config.name).textContent =
                "尚未选择文件";

        });


        document.getElementById("resultPanel").hidden = true;


        calculateBtn.disabled = true;


        statusEl.textContent =
            "请至少上传一种玩法的文件。";

    });
