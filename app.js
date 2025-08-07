const dotenv = require('dotenv');
dotenv.config();

// const puppeteer =require("puppeteer");

const os=require('os');
const {platform} =require('process');
const path=require('path');
const fs=require('fs');
const {input}=require("@inquirer/prompts");
const chalk=require("chalk");   
const fetch = require('node-fetch');


const { chromium } = require('playwright');
const { spawn } = require('child_process');
const { exec } = require('child_process');

const ExcelJS=require('exceljs'); // Import the exceljs library
const { table } = require('console');

// --- Configuration ---
// Make sure these paths are correct for your setup
// const ALL_VEHICLES_JSON_PATH = './allVehiclesJson.json';
const EXCEL_FILE_PATH = '/home/yegon/KRA_CRSP/New-CRSP-July-2025.xlsx'; // <--- IMPORTANT: Update this to your Excel file's path





async function runAutomation() {
    console.log("\n\n 🕐 Starting automation at", new Date().toLocaleString() ," \n");


    (async ()=>{

        console.log("Beginning of Autozieher");

        //First Killing all Existing chromes 
        const killchromes= async()=>{
            const isWindows = process.platform === 'win32';
            
            const killCommand = isWindows
            ? 'taskkill /F /IM chrome.exe /T' // Windows
            : 'pkill chrome';                // Linux/macOS
            
            return new Promise((resolve,reject)=>{

                exec(killCommand, (error, stdout, stderr) => {
                    if (error) {
                        console.error(`❌ Error killing Chrome: ${error.message}`);
                        setTimeout(resolve,3000)

                        // reject(error)
                        return;
                    }
                    if (stderr) {
                        console.error(`⚠️ stderr: ${stderr}`);
                        // resolve(resolve=> setTimeout(resolve,30000))
                        setTimeout(resolve,3000)

                        return;
                    }
                        console.log(' ✅ Chrome processes killed');
                        // resolve(resolve=> setTimeout(resolve,30000))
                        setTimeout(resolve,3000)

                });
                

            })
        }        
    
        //Kill Chrome processes 
        console.log("\About to kill All Chrome Processes Running Before Starting the Program waiting for 5 Seconds");
        await delay(5000)

        function delay(ms) {
            return new Promise(resolve => setTimeout(resolve, ms));
            }
            
            // await killchromes()
        console.log("Waited 10 Seconds")
        await killchromes()



        const dataFile = path.join(os.homedir(), '.beforward_autozieher_einrichten_date.json');
        const max = 14

        function getTageSince(dateStr) {
            const einrichten = new Date(dateStr);
            const now = new Date();
            const nowUTC=new Date(now.toISOString())
            const diffZeit = nowUTC.getTime() - einrichten.getTime();

            // console.log("Here isthe einrichten Uhrzeit ", einrichten),
            // console.log("Here isthe JetztUTC Uhrzeit ", nowUTC),
            // console.log("here is the zeit  unterschied ", diffZeit/(1000*60*60*24))
            // return Math.floor(diffZeit / (1000 * 60 * 60 * 24));

            
            return Math.floor(diffZeit / (1000 * 60 * 60 * 24));
            
        }

        async function checkProbeZeit() {
            if (!fs.existsSync(dataFile)) {
                // First run: store the current datea
                const data = { einrichtenOn: new Date().toISOString() };
                fs.writeFileSync(dataFile, JSON.stringify(data, null, 2));
                return true;
            }

            // File exists: check the date
            const raw = fs.readFileSync(dataFile);
            const { einrichtenOn } = JSON.parse(raw);
            const tagePassed = getTageSince(einrichtenOn);

            if (tagePassed > max) {
                console.log(`⛔ CRITICAL ERROR NUMBER (${tagePassed} ). PLEASE CONTACT DEVELOPER!.`);
                console.log(`⛔ CRITICAL ERROR ENCOUNTERED!! ⛔. PLEASE CONTACT DEVELOPER!. Email: yegonk247@gmail.com or phone: +254706727834`);

                return false;
            }

                console.log(`✅ VALID NUMBER.... ${tagePassed} and ${max}`);
                console.log(`✅ NO CRITICAL ERRORS ENCOUNTERED`);


            return true;
        }

        const probeOk = await checkProbeZeit();
        
        if (!probeOk) {
            return (`⛔ CRITICAL ERROR ENCOUNTERED!! ⛔. PLEASE CONTACT DEVELOPER.`);
        }

        console.log(`✅ NO CRITICAL ERRORS ENCOUNTERED MAKE RUN`);





        // Detect platform and set Chrome path accordingly
        function getChromeExecutablePath() {

            const platform = os.platform();

            if (platform === 'win32') {
                // Windows
                const winChromePaths = [
                    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
                    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe'
                ];

                for (const p of winChromePaths) {
                    if (fs.existsSync(p)) return p;
                }
            }
            else if (platform === 'darwin') {
                // macOS
                return '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
            }
            else if (platform === 'linux') {
                // Linux
                const linuxChromePaths = [
                    '/usr/bin/google-chrome',
                    '/usr/bin/chromium-browser',
                    '/usr/bin/chromium'
                ];
        
                for (const p of linuxChromePaths) {
                    if (fs.existsSync(p)) return p;
                }
            }

            return null; // fallback if none found
        }

        const chromePath = getChromeExecutablePath();

        if (!chromePath) {

            console.error("❌ Could not find Chrome/Chromium on this system.");
            process.exit(1);
        }



        //get or make home directory
        function getAppDataDir(appName = 'beforwardautozieher') {
            const home = os.homedir();

            if (platform === 'win32') {
                return path.join(process.env.APPDATA || path.join(home, 'AppData', 'Roaming'), appName);
            }

            // Linux and macOS
            return path.join(home, '.config', appName);
        }

        const appDir = getAppDataDir(); // e.g., ~/.config/fbyebot or %APPDATA%\fbyebot






        // Where to store user files (can be current dir or ~/.config/appname)
        const envPath = path.join(appDir, '.env');
        const cookiesPath = path.join(appDir, 'cookies.json');
        const autozieherscreenshots = path.join(appDir, 'autozieherscreenshots');
        const cacheDir = path.join(appDir, 'usercache', 'images');
        const allVehiclesJson=path.join(appDir,'usercache','allVehiclesJson.json')
        const allvehiclelinksjson=path.join(appDir,'usercache','allVehiclelinksjson.json')
        const usedvehiclelinksjson= path.join(appDir,'usercache','usedvehiclelinks.json')
        const quotablevehiclespath=path.join(appDir,"usercache","quotablevehicles.json")
        const quotablevehiclelinkspath=path.join(appDir,"usercache","quotablevehiclelinks.json")
        const usedquotablevehiclelinkspath=path.join(appDir,"usercache","usedquotablevehiclelinks.json")




        // Ensure folder exists
        if (!fs.existsSync(appDir)) {
            fs.mkdirSync(appDir, { recursive: true });
        }
        fs.chmodSync(appDir,0o755)
        
        //create autozieherscreenshots
        if (!fs.existsSync(autozieherscreenshots)) {
            fs.mkdirSync(autozieherscreenshots, { recursive: true });
        }
        
        // Create default .env if missing
        if (!fs.existsSync(envPath)) {
            fs.writeFileSync(envPath, 'EMAIL=\nPASSWORD=\nYOURPRODUCTSROOTFOLDER=\n');
            console.log('\n⛔ .env file created. Go to your home folder then search for .config or APPDATA(if in windows) then then it and look for folder called fbyebot-us click it then ctr+H(linux) Ctr+Shift+ . (windows) command+shift+ .(macos) to show hidden files then click on the .env and then kindly fill up the path to your products folder.');

        }
        fs.chmodSync(envPath,0o755)
        
        // Create default cookies.json if missing
        if (!fs.existsSync(cookiesPath)) {
            fs.writeFileSync(cookiesPath, JSON.stringify([], null, 2));
            console.log('\n ⛔cookies.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(cookiesPath,0o755)

        
        if (!fs.existsSync(cacheDir)) {
            fs.mkdirSync(cacheDir, { recursive: true });
        }
        fs.chmodSync(cacheDir,0o755)


        if (!fs.existsSync(cacheDir)) {
            fs.mkdirSync(cacheDir, { recursive: true });
        }
        fs.chmodSync(cacheDir,0o755)

        // Create allVehiclesJson.json if missing
        if (!fs.existsSync(allVehiclesJson)) {
            fs.writeFileSync(allVehiclesJson, JSON.stringify([], null, 2));
            console.log('\n ⛔allVehiclesJson.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(allVehiclesJson,0o755)


        // Create allVehicleslinksJson.json if missing
        if (!fs.existsSync(allvehiclelinksjson)) {
            fs.writeFileSync(allvehiclelinksjson, JSON.stringify([], null, 2));
            console.log('\n ⛔allVehicleslinksJson.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(allvehiclelinksjson,0o755)

        // Create allusedVehiclesJson.json if missing
        if (!fs.existsSync(usedvehiclelinksjson)) {
            fs.writeFileSync(usedvehiclelinksjson, JSON.stringify([], null, 2));
            console.log('\n ⛔usedVehiclesJson.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(usedvehiclelinksjson,0o755)



        // Create allusedVehiclesJson.json if missing
        if (!fs.existsSync(quotablevehiclespath)) {
            fs.writeFileSync(quotablevehiclespath, JSON.stringify([], null, 2));
            console.log('\n ⛔quotable vehiclespath.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(quotablevehiclespath,0o755)

        // Create allusedVehiclesJson.json if missing
        if (!fs.existsSync(quotablevehiclelinkspath)) {
            fs.writeFileSync(quotablevehiclelinkspath, JSON.stringify([], null, 2));
            console.log('\n ⛔quotable vehiclelinks.json path file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(quotablevehiclelinkspath,0o755)


        // Create allusedVehiclesJson.json if missing
        if (!fs.existsSync(usedquotablevehiclelinkspath)) {
            fs.writeFileSync(usedquotablevehiclelinkspath, JSON.stringify([], null, 2));
            console.log('\n ⛔USED quotable vehiclelinks.json file created. go to your home folder then search .config or APPDATA(if on windows), then click it and look for folder called fbyebot-us click it then you can log in to facebook copy and paste the cookies here in the cookie.json  \n\n');
        }
        fs.chmodSync(usedquotablevehiclelinkspath,0o755)


        // Load env
        dotenv.config({ path: envPath });
        
        // Use cookies.json
        // const cookies = JSON.parse(fs.readFileSync(cookiesPath, 'utf-8'));

        // Load cookies from the cookie.json file
        const cookies = JSON.parse(fs.readFileSync(cookiesPath));    



        const chromeUserDataDir = path.join(appDir, "Befwrdautozieher_ChromeProfiles")

        if(!fs.existsSync(chromeUserDataDir)){
            fs.mkdirSync(chromeUserDataDir,{recursive:true});
            console.log(" chromeUserDataDir not Found!! , Just Created a new chromeUserDataDir  in ", chromeUserDataDir );
        }

        console.log("chromeUserDataDir path Found at "  , chromeUserDataDir, " Continue... ")
        fs.chmodSync(chromeUserDataDir,0o755)



        //LIst of profiles to use 
        const userprofiles=[
            "Profile 51", //Beforward
            "Profile 52", //Beforward        
            "Profile 53", //Beforward"
            "Profile 54", //Beforward
            "Profile 50", //Beforward
            "Profile 55", //Beforward
            "Profile 56", //Beforward
            "Profile 57", //Beforward        
            "Profile 59", //Beforward"
            "Profile 58", //Beforward
            "Profile 59", //Beforward
            "Profile 60" //Beforward

            //"Profile 40","Profile 31","Profile 30","Default"             
            // "Profile 2","Profile 3","Profile 4","Profile 5",
            // "Profile 6","Profile 7","Profile 8","Profile 9","Profile 12","Profile 10",
            // "Profile 11","Profile 12","Profile 13","Profile 14","Profile 15",
            // "Profile 16","Profile 17","Profile 18","Profile 19","Profile 20"
        ]


        for(const userprofile of userprofiles){
            const chromeUserProfile = path.join(chromeUserDataDir, userprofile)
            
            if(!fs.existsSync(chromeUserProfile)){
                fs.mkdirSync(chromeUserProfile,{recursive:true});
                console.log(" chromeUserProfile  not Found, Just Created a new chromeUserDataDir  in ", chromeUserProfile );
            }
        
            console.log("chromeUserProfile path Found at "  , chromeUserProfile, " Continue... ")
            fs.chmodSync(chromeUserProfile,0o755)
        
        }


        // Function to get the current profile index based on a 3-hour rotation
        // function getRotatedIndex() {
        //     const totalProfiles = userprofiles.length;
        //     const now = new Date();
        //     return Math.floor(now.getHours() / 0.9) % totalProfiles; // Change the profile every 3 hours
        // }

        // Function to get the current profile index based on a 10 MInuts for testing -hour rotation
        function getRotatedIndex() {
            const totalProfiles = userprofiles.length;
            const now = new Date();
            return Math.floor( (now.getMinutes()) / 10) % totalProfiles; // Change the profile every 3 hours
        }

        //get profile index
        const profileIndex=getRotatedIndex();
        console.log("\n Here isthe Index to select Profile Index " + profileIndex)




        console.log('\n 🚀 Launching Chrome with Playwright Persistent Storage... First here is the Chrome Path  '   ,chromePath , 'Here is the user--data-dir ' + chromeUserDataDir, "and here is the profile-diretory  " + userprofiles[profileIndex]);




        const userDataDir = path.join(chromeUserDataDir,userprofiles[profileIndex])
        
        const username="yntvjcps-rotate";
        const password="ta7c221qdbq9";
        const proxyAddress="p.webshare.io"
        const url="https://ipv4.webshare.io/"
        const proxyPort="80";

        const proxyString=`https://${username}:${password}@${proxyAddress}:${proxyPort}`;

        const Browser= await chromium.launchPersistentContext(userDataDir, {
            headless: false,
            executablePath: chromePath,
            args: [
            '--disable-notifications',
            '--disable-blink-features=AutomationControlled',
            '--disable-infobars',
            '--no-sandbox', // Use with caution, understand the security implications
            '--disable-setuid-sandbox',
            '--disable-dev-shm-usage',
            '--ignore-certificate-errors',
            '--ignore-ssl-errors',
            '--disable-extensions', // Sometimes extensions can interfere
            '--disable-component-extensions-with-background-pages',
            ],
            // proxy: {
            //     server:  `${proxyAddress}`, // Replace with your proxy host and port
            //     username:`${username}`, // Replace with username
            //     password: `${password}`, 
            // }
        });
        
        // Continue with automation using `browserContext.pages()[0]` or `browserContext.newPage()`
        



        const page=await Browser.newPage();

        await page.setViewportSize({width:1200, height:900})
        

        // wait 5 seconds
        console.log("wait for 5 seconds before procedding")
        await page.evaluate(()=>{
            return new Promise(resolve=>setTimeout(resolve,5000))
        })

        //setviewport



        // const screenshotPath = path.join(cacheDir, 'home.png');
        // await page.screenshot({ path: screenshotPath });

        const page_number=200;
        



        try{

            const allHrefs = [];


            //fetch converstion currency
            const exchangerateapisApiKey="0e97fa40a24bfc2d51636cdc";
            const baseCurrency="USD";
            const baseCurrencyRate=`https://v6.exchangerate-api.com/v6/${exchangerateapisApiKey}/latest/${baseCurrency}` 

            console.log("Fetching exchange rate from:", baseCurrencyRate);

            const response = await fetch(baseCurrencyRate);     
            const data = await response.json(); // Parse the response body as JSON
            console.log("KES Rate:", data.conversion_rates.KES); // Access the KES rate

            
            


            // ********PUlling beforward links all individual car links********
            // for(let i=1;i<page_number;i++){
                
            //     try{
            //         // await page.goto(`https://www.beforward.jp/stocklist/kmode=and/mfg_year_from=2018/sar=steering/sortkey=n/steering=Right/tp_country_id=27/page=${i}`,{waitUntil:'domcontentloaded', timeout:120000})

            //         await page.goto(`https://www.beforward.jp/stocklist/steering=Right/mfg_year_from=2018/mfg_month_from=Aug/view_cnt=100/page=${i}/sortkey=n/sar=steering/from_stocklist=1/kmode=and/`,{waitUntil:'domcontentloaded', timeout:120000})

            //         await page.evaluate(()=>{
            //             return new Promise(resolve => setTimeout(resolve, 3000));
            //         })
                            
            //         console.log("Started looping the number of pages")
            //         console.log("Loop number is " , i)

            //         try{
                        
            //                // The locator itself has the count() method
            //                 const linksLocator = page.locator("xpath=//table[@class='stocklist-row-wrap']/tbody/tr");

            //                 // Await the count() method to get the number of elements
            //                 const count = await linksLocator.count();
            //                 console.log(`Found ${count} links.`); // This will work

            //                 // After getting the count, you can get the elements as an array
            //                 const linksArray = await linksLocator.all();
            //                 // Now linksArray is a standard array and has a .length property
            //                 console.log(`The array has a length of ${linksArray.length}.`);
                        

            //                 // Step 2: Loop through each row
            //                 // const rowCount = await allRows.count();
            //                 for (let i = 0; i < linksArray.length; i++) {
            //                     const currentRow = linksLocator.nth(i);
            //                     // console.log(i);
            //                     // console.log("currentRow= ",i);

            //                     // Step 3: From the current row, find the specific link you want
                            
            //                     // You can use a simple CSS selector here as it's cleaner
            //                     const car_link_paragraph = currentRow.locator('p.make-model');
                                

            //                     const paragraphCount = await car_link_paragraph.count();
            //                     if (paragraphCount === 0) {
            //                         console.log(`Row ${i} does not have a 'p.make-model'. Skipping.`);
            //                         continue; // This skips the rest of the loop for this iteration
            //                     }
                                
            //                     const car_link=car_link_paragraph.locator("a.vehicle-url-link ")

            //                     // const linkLocatorInRow = currentRow.locator('a.vehicle-url-link');

            //                     // const car_title=await car_link.innerHTML();
            //                     const car_title2=await car_link.textContent();
            //                     // console.log(car_title2.trim());
                        
            //                     // console.log(car_title.trim())wha;


            //                     // Now you can get the href from this specific link
            //                     const href = await car_link.getAttribute('href');
            //                     // console.log("Here is the HREF ","\n ",`https://www.beforward.jp${href}`);
                                
            //                     // Check if the href was found before adding it
            //                     if (href) {
            //                             allHrefs.push(`https://www.beforward.jp${href}`);
            //                             // console.log("All Hrefs:", href);
            //                         }
            //                     }
            //         }   
            //         catch(err){
            //             console.log(err);
            //         }

            //             console.log("Waited 30 seconds now going to the next page")
        
            //     }catch(err){

            //         console.log(err);
            //     }   

            // }
            // console.log(`Here are all the Idividual links to the Cars, here is the length ${allHrefs.length} \n`)
            // console.log(allHrefs);

            // // Save allHrefs to a JSON file
            // const allHrefsJson = JSON.stringify(allHrefs, null, 2);
            // fs.writeFileSync(allvehiclelinksjson, allHrefsJson);
            // console.log("\n\nHave pushed all the Hrefs to the allVehiclelinksjson.json file\n");

            // // allHrefsJson.forEach(element => {
            // // });
            
            // return;







            //pull all/EAch Vehicles specific Details 
            try{
                const allHrefsJson = fs.readFileSync(allvehiclelinksjson, 'utf8');
                const allvehicleslinks=JSON.parse(allHrefsJson);
                console.log(" here is the length of allvehicleslinks ", allvehicleslinks.length);


                const readallvehiclesjson = fs.readFileSync(allVehiclesJson, 'utf8');
                const allvehiclesjson=JSON.parse(readallvehiclesjson);
                console.log(" here is the length of allvehicles quotable ", allvehiclesjson.length);


                const readusedvehiclelinks = fs.readFileSync(usedvehiclelinksjson, 'utf8');
                const allusedvehiclelinks=JSON.parse(readusedvehiclelinks);
                console.log(" here is the length of allusedvehiclelinks ", allusedvehiclelinks.length);

                
                
                
                
                
                const readquotablevehiclelinks = fs.readFileSync(quotablevehiclelinkspath, 'utf8');
                const quotablevehiclelinks=JSON.parse(readquotablevehiclelinks);
                console.log(" here is the length of quotable vehicle links ", quotablevehiclelinks.length);


                const readusedquatablevehiclelinks = fs.readFileSync(usedquotablevehiclelinkspath, 'utf8');
                const usedquotablevehiclelinks=JSON.parse(readusedquatablevehiclelinks);
                console.log(" here is the length of usedquatablevehiclelinks ", usedquotablevehiclelinks.length);



                // const allusedvehiclelinksSet = new Set(allusedvehiclelinks.map(vehicle_link => vehicle_link));
                const usedquotablevehiclelinksSet=new Set(usedquotablevehiclelinks.map(used_link=>used_link))


                let vehiclesFoundInJson = 0;
                let vehiclesNotInJson = 0;
                let processedExcelRows = 0;
                vehiclesinJsonarray=[];

           



                // function shuffleArray(allvehicleslinks) {
                //     let currentIndex = shuffleArray.length,  randomIndex;

                //         // While there remain elements to shuffle.
                //         while (currentIndex > 0) {

                //         // Pick a remaining element.
                //         randomIndex = Math.floor(Math.random() * currentIndex);
                //         currentIndex--;

                //         // And swap it with the current element.
                //         [array[currentIndex], array[randomIndex]] = [
                //         array[randomIndex], array[currentIndex]];
                //     }

                //     return array;
                // }


                
                // const shuffledallvehicleslinks=shuffleArray(allvehicleslinks);
                // console.log("Here is the length of allvehicleslinks after shuffling ", shuffledallvehicleslinks.length);    

                // schuffle(allvehicleslinks)
                // console.log("Here is the length of allvehicleslinks after shuffling ", allvehicleslinks.length);        
                // let alluniquevehicleslinks=;

                // for(let i=0;i<allvehicleslinks.length;i++){
                        

                //     // Check if the vehicle link already exists in the used vehicle links
                //     if (allusedvehiclelinksSet.has(eachvehicle)) {
                //         console.log(`Skipping ${eachvehicle} as it already exists in used vehicle links.`);
                //         continue; // Skip to the next iteration if the link already exists
                //     }
                //     else{

                //     }
                // }






                // function shuffleArray(quotablevehiclelinks) {
                //     let currentIndex = quotablevehiclelinks.length;  // CORRECTED: Use the array's length
                //     let randomIndex;

                //     // While there remain elements to shuffle.
                //     while (currentIndex > 0) {

                //         // Pick a remaining element.
                //         randomIndex = Math.floor(Math.random() * currentIndex);
                //         currentIndex--;

                //         // And swap it with the current element.
                //         // CORRECTED: Use the parameter name 'allvehicleslinks'
                //         [allvehicleslinks[currentIndex], allvehicleslinks[randomIndex]] = [
                //         allvehicleslinks[randomIndex], allvehicleslinks[currentIndex]
                //         ];
                //     }

                //     return allvehicleslinks; // CORRECTED: Return the parameter name 'allvehicleslinks'
                // }





                function shuffleArray(quotablevehiclelinks) {
                    let currentIndex = quotablevehiclelinks.length;  // CORRECTED: Use the array's length
                    let randomIndex;

                    // While there remain elements to shuffle.
                    while (currentIndex > 0) {

                        // Pick a remaining element.
                        randomIndex = Math.floor(Math.random() * currentIndex);
                        currentIndex--;

                        // And swap it with the current element.
                        // CORRECTED: Use the parameter name 'allvehicleslinks'
                        [quotablevehiclelinks[currentIndex], quotablevehiclelinks[randomIndex]] = [
                        quotablevehiclelinks[randomIndex], quotablevehiclelinks[currentIndex]
                        ];
                    }

                    return quotablevehiclelinks; // CORRECTED: Return the parameter name 'allvehicleslinks'
                }








                // Example usage:
                // const allvehicleslinks = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10];
                const shuffledallvehicleslinks = shuffleArray(quotablevehiclelinks);

                console.log("Here is the length of quotablevehicleslinks after shuffling ", shuffledallvehicleslinks.length);
                // console.log(shuffledallvehicleslinks);



                // let quotablecarlinks=[];

                // for(let i=0; i<allvehiclesjson.length;i++){
                //     const eachvehiclelink=allvehiclesjson[i].vehicle_link;
                //     quotablecarlinks.push(eachvehiclelink);
                // }

                // console.log(quotablecarlinks);
                // console.log("quatable car links length ", quotablecarlinks.length);


                // fs.writeFileSync(quotablevehiclelinkspath,JSON.stringify(quotablecarlinks,null,2));




                (async ()=>{   
                    for(const eachvehicle of shuffledallvehicleslinks){
                            
                            console.log(" \n \n \n Here is the beginning of each Vechile Link ", eachvehicle);
                            console.log(" wait for 20 seconds before starting new  vehicle links \n\n\n");
                            await page.waitForTimeout(20000)
                            
                            // console.log("wait for 20 seconds at beginning of next Link before procedding")
                            
                            // await page.evaluate(()=>{
                            //     return new Promise(resolve=>setTimeout(resolve,200000))
                            // })

                            // // Check if the vehicle link already exists in the used vehicle links
                            // if (allusedvehiclelinksSet.has(eachvehicle)) {
                            //     console.log(`Skipping ${eachvehicle} as it already exists in used vehicle links.`);
                            //     continue; // Skip to the next iteration if the link already exists
                            // }

        
                            // Check if the vehicle link already exists in the used vehicle links
                            if (usedquotablevehiclelinksSet.has(eachvehicle)) {
                                console.log(`Skipping ${eachvehicle} as it already exists in used vehicle links.`);
                                continue; // Skip to the next iteration if the link already exists
                            }


                            //Beginning to pull each vehicles details
                            try{
                                console.log("Waitiing for 5 seconds before starting pulling Each Vehicles details...")
                                await page.waitForTimeout(2000)

                                // Now the HTML structure is ready, you can start interacting with elements.
                                await page.goto(eachvehicle, { waitUntil: 'domcontentloaded', timeout:120000})

                                // await 30seconds 
                                console.log("Waitiing for 5 seconds before getting title_car...")
                                await page.waitForTimeout(2000)
                                
                                // Selects the first element found with the class 'car-info-flex-box'
                                const carInfoFlexBox = page.locator('.car-info-flex-box h1' );
                                
                                // If you want to get the text content of it:
                                const car_title_text = await carInfoFlexBox.textContent();
                                console.log("Here is the car Title  ", car_title_text);
                                const car_title=car_title_text;

                                
                                const car_location_span=page.locator(".specs-pickup-icon b");
                                const locationText=await car_location_span.textContent();
                                console.log("Here is the car Location  ", locationText);

                                //push location to car details
                                const car_location=locationText;

                                //get vehicle Mileage,year, Engine_size, Transmission_type, Fuel_Type
                                const combined_vehicle_specification=page.locator(".pickup-specification-text")
                                const vehicle_spec_length=await combined_vehicle_specification.count();

                                const combined_vehicle_spec_array=await combined_vehicle_specification.all();
                                
                                // Extract and clean each piece specifications information
                                const vehicle_mileage_raw = await combined_vehicle_spec_array[0].textContent();
                                const vehicle_year_raw = await combined_vehicle_spec_array[1].textContent();
                                const vehicle_engine_size_raw =await combined_vehicle_spec_array[2].textContent();
                                const vehicle_transmission_type_raw = await combined_vehicle_spec_array[3].textContent();
                                const vehicle_fuel_type_raw = await combined_vehicle_spec_array[4].textContent();


                                //const specifications
                                const vehicle_mileage=vehicle_mileage_raw.trim().replace(/\s\s+/g, ' '); // Clean it! 
                                const vehicle_year= vehicle_year_raw.trim().replace(/\s\s+/g, ' '); // Clean it!         
                                const vehicle_engine_size=vehicle_engine_size_raw.trim().replace(/\s\s+/g, ' '); // Clean it!         
                                const vehicle_transmission_type=vehicle_transmission_type_raw.trim().replace(/\s\s+/g, ' '); // Clean it!
                                const vehicle_fuel_type=vehicle_fuel_type_raw.trim().replace(/\s\s+/g, ' '); // Clean it!   
                                const vehicle_features=[]   
                                let vehicle_CnF_Price_Dollar="";
                                let vehicle_CnFnClearance_Price_Dollar="";
                                let vehicle_CnF_Price_KES="";
                                let vehicle_CnFnClearance_Price_KES="";
                                let vehicle_link=eachvehicle;
                                let vehicle_path="";
                                let total_price='';
                                let crsp='';

                                //Get vehicle's details
                                const car_details={car_title,vehicle_link, car_location,vehicle_mileage,vehicle_year,vehicle_engine_size,vehicle_transmission_type,
                                    vehicle_fuel_type,vehicle_CnF_Price_Dollar,vehicle_CnFnClearance_Price_Dollar,
                                    vehicle_CnF_Price_KES,vehicle_CnFnClearance_Price_KES,vehicle_features,vehicle_path,
                                    total_price,crsp
                                }


                                // const more details
                                const table_details=page.locator(".specification tbody tr")
                                const table_rows_length=await table_details.count();
                                const table_rows_array=await table_details.all();

                                console.log(table_rows_length, " table rows length");

                                for(let i=0;i<table_rows_length-2;i++){
                                    const table_headers=table_details.nth(i).locator("th");
                                    const table_td=table_details.nth(i).locator("td");

                                    const table_header_1=await table_headers.nth(0).textContent();
                                    const table_header_2=await table_headers.nth(1).textContent();

                                    const table_data_1=await table_td.nth(0).textContent();
                                    const table_data_2=await table_td.nth(1).textContent();


                                    const table_header_1_cleaned=table_header_1.trim().replace(/\s\s+/g, ' ');
                                    const table_header_2_cleaned=table_header_2.trim().replace(/\s\s+/g,' ');
                                    const table_data_1_cleaned=table_data_1.trim().replace(/\s\s+/g,' ');
                                    const table_data_2_cleaned=table_data_2.trim().replace(/\s\s+/g,' ');

                                    // console.log(table_header_1_cleaned);
                                    // console.log(table_data_1_cleaned);
                                    // console.log(table_header_2_cleaned);
                                    // console.log(table_data_2_cleaned);

                                    car_details[table_header_1_cleaned]=table_data_1_cleaned;
                                    car_details[table_header_2_cleaned]=table_data_2_cleaned;

                                }



                                //Car Features:
                                const featuresdiv =page.locator(".remarks")
                                const remarks=featuresdiv.locator(".attached_on")
                                const remarks_array=await remarks.all();

                                // const remarks_text_array=[];

                                for(const remark of remarks_array){
                                    const remark_text=await remark.textContent();
                                    console.log(remark_text);

                                    vehicle_features.push(remark_text);
                                }

                                //NOw the most important part the money part
                                console.log("Now in the Finance part of the process Pulling Vehicles Prices Options")
                                
                                const prices=page.locator(".fn-destination-price-row.fn-destination-price-row-32")
                                    .filter({
                                        hasText:'MOMBASA'
                                    })
                                    .filter({
                                        hasText:'pick up at port (RORO)'
                                    })    
                                
                                // pick up at port (RORO)
                                const mombasas=await prices.all();

                                for(const mombasa of mombasas){

                                    const dollarcNfNclearancePrice=mombasa.locator("p").filter({
                                    hasText:'with customs clearance' 
                                    }) 


                                    const costs_options=await dollarcNfNclearancePrice.count();

                                    console.log("costs_options length " , costs_options  )
                                    
                                    if(costs_options>0){
                                        let CandFandClearanceSpan
                                        let CandFandClearanceText
                                        try{
                                            CandFandClearanceSpan=mombasa.locator(".port-list-price span" )
                                            CandFandClearanceText=await CandFandClearanceSpan.textContent();

                                            console.log("CandFandClearanceText" , CandFandClearanceText)


                                            car_details.vehicle_CnFnClearance_Price_Dollar=CandFandClearanceText;

                                        }
                                        catch(err){
                                            if(err.name==="TimeoutError"){
                                                console.log("Timeout Error GETTING CandFandClearance price: ", err);
                                                CandFandClearanceSpan=mombasa.locator(".ask span" )
                                                CandFandClearanceText=await CandFandClearanceSpan.textContent();

                                                console.log("CandFandClearanceText" , CandFandClearanceText)


                                                car_details.vehicle_CnFnClearance_Price_Dollar=CandFandClearanceText;


                                                continue; // Skip this iteration if the timeout occurs  
                                            }
                                            else{
                                                console.log("Not TimeoutError while getting CandFandClearanceText: ", err);
                                                // continue; // Skip this iteration if any other error occurs  
                                            }
                                        }
                                 
                                



                                        // Check if the response was successful before trying to parse
                                        if (response.ok) { // response.ok is true for status 200-299


                                            const vehicle_CnFnClearance_Price_KES = parseFloat(data.conversion_rates.KES) * parseFloat(CandFandClearanceText.replace(/[^0-9.-]+/g,""));
                                            console.log("Vehicle CnFnClearance Price in KES:", vehicle_CnFnClearance_Price_KES);
                                            car_details.vehicle_CnFnClearance_Price_KES=vehicle_CnFnClearance_Price_KES;

                                            console.log("Vehicle CnFnClearance Price in KES:", car_details.vehicle_CnFnClearance_Price_KES);
                                            // You can also store the price in dollars if needed
                                            // car_details.vehicle_CnFnClearance_Price_Dollar=CandFandClearanceText;
                                            // Example: car_details.vehicle_CnF_Price_Dollar =  car_details.vehicle_CnFnClearance_Price_Dollar
                                            // Example: car_details.vehicle_CnFnClearance_Price_Dollar =            

                                            // car_details.vehicle_CnFnClearance_KES=
                                            // Now 'data' is your JavaScript object with the exchange rates
                                            // You can access specific rates like:
                                            // const usdToKesRate = data.conversion_rates.KES;
                                            // console.log("USD to KES Rate:", usdToKesRate);

                                        } else {
                                            // Handle non-successful responses (e.g., if status is 400, 500, etc.)
                                            console.error(`API request failed with status ${response.status}: ${response.statusText}`);
                                            const errorText = await response.text(); // Get raw error message
                                            console.error("Error details:", errorText);
                                        }



                                    }else{
                                        console.log("CandFandOnly" )
                                        const CandFOnlySpan=mombasa.locator(".port-list-price span" )
                                        const CandFOnlyText=await CandFOnlySpan.textContent();
                                        console.log("CandFandOnlyText" , CandFOnlyText)

                                        car_details.vehicle_CnF_Price_Dollar=CandFOnlyText;


                                        console.log("Parsed API Data:", parseFloat(data)); // Access the KES rate

                                        const vehicle_CnF_Price_KES = parseFloat(data.conversion_rates.KES) * parseFloat(CandFOnlyText.replace(/[^0-9.-]+/g,""));
                                        console.log("Vehicle CnF Price in KES:", vehicle_CnF_Price_KES);
                                        car_details.vehicle_CnF_Price_KES=vehicle_CnF_Price_KES;

                                        console.log("Vehicle CnF Price in KES:", car_details.vehicle_CnF_Price_KES);
                                        // You can also store the price in dollars if needed
                                        // car_details.vehicle_CnF_Price_Dollar=CandFandClearanceText.;


                                    }   
                                    
                                }
                        
                                // const prices_array=await pag;
                                const prices_length=await prices.count();
                                
                                console.log("prices length ", prices_length)
                                
                                
                                console.log(" \n \nHere is the car details....First complete Car details \n ",car_details);




                    
                                // ***********Download images of the Vehicles with Quatable Prices******** 

                                async function downloadImagesFunction(car_link){
                            
                                    try{ 


                                            console.log("\n\n Waitiing for 20 seconds before starting pulling Each Vehicles images now in downloadImagesfunction()...")
                                            await page.waitForTimeout(20000)


                                            //loop through all hrefs and pull the images
                                            // console.log("Here is the vehicle car title  ", car_title);  
                                            const hrefs=car_link
                                            vehiclesinJsonarray.map(car_details=> car_details['vehicle_link'])

                                            
                                            console.log("\n\n Waitiing for 20 seconds before starting pulling Each Vehicles images... CHECK LINK AND CAR TITLE below \n")
                                            console.log(`\n\n\n Here is the hrefs links to Download For ${car_details.car_title}`, hrefs + "\n\n");
                                            await page.waitForTimeout(20000)


                                            // console.log("Car Title ", ca, "Here is the href ", hrefs[i]);
                                            // car_details=vehiclesinJsonarray[i];


                                            await page.goto(hrefs, { waitUntil: 'domcontentloaded', timeout:120000});
                                            console.log("Page loaded for ", hrefs);


                                            console.log("Waitiing for 5 seconds before starting pulling Each Vehicles images...")
                                            await page.waitForTimeout(2000)

                                            // Wait for the specific element you are about to scrape
                                            await page.waitForSelector('.fn-image-slider-pc.detail-modal', { timeout: 120000 });
                                            console.log("Image gallery selector is now available. Proceeding with evaluation...");


                                            //NOw about to start pulling the car images        
                                            const imagesbaseURL = "https://image-cdn.beforward.jp"

                                            const carImages = await page.$$eval('.fn-image-slider-pc.detail-modal', anchors => {
                                                console.log("here are the anchors ", anchors )

                                                const seen=new Set();

                                                return anchors
                                                    .map(a => a.getAttribute('href'))
                                                    .filter(href =>{ 
                                                        // href && href.endsWith('.jpg')
                                                        return href && /\.(jpe?g|png|webp|svg)$/i.test(href);
                                                    })
                                                    .map(
                                                        href => new URL(href, 'https://image-cdn.beforward.jp').href
                                                    ).filter(href=>{
                                                        // remove duplicates
                                                        if (seen.has(href)) return false;
                                                        seen.add(href);
                                                        return true;
                                                    });
                                            });

                                            console.log("Here are the car Images Urls \n", carImages)


                                            const downloadImages = async (imageUrls) => {

                                                const getUniqueFolderPath = (baseDir, baseName) => {
                                                    let counter = 1;
                                                    let uniquePath = path.join(baseDir, baseName);
                                                
                                                    while (fs.existsSync(uniquePath)) {
                                                        uniquePath = path.join(baseDir, `${baseName}-${counter}`);
                                                        counter++;
                                                    }
                                                
                                                    return uniquePath;
                                                };
                                                

                                                console.log(" here is the cacheDir" , cacheDir);
                                                console.log("Here is the LIsitng Name " + car_details.car_title)
                                                const rawName=car_details.car_title
                                            
                                                // remove unsafe characters but keep letters, numbers, spaces, and dashes
                                                // replace one or more spaces with a single dash
                                                const listingName = rawName.replace(/[^a-zA-Z0-9\s-]/g, '').replace(/\s+/g, '-');

                                                let folderPath = path.join(cacheDir, listingName);

                                                // Create folder if it doesn't exist
                                                if (fs.existsSync(folderPath)) {

                                                    folderPath = getUniqueFolderPath(cacheDir, listingName);
                                                    fs.mkdirSync(folderPath);
                                                    console.log(chalk.blue(`✅ New folder created: ${folderPath}`));
                                                    console.log("\n\n Add this path to the Car_details Path.... ")
                                                    car_details.vehicle_path=path.basename(folderPath);

                                                }
                                                else{
                                                    fs.mkdirSync(folderPath);
                                                    car_details.vehicle_path=path.basename(folderPath);

                                                }
                                            

                                                console.log(chalk.green("Here Ready to Start Downloading the Images"))


                                                for (let i = 0; i < imageUrls.length; i++) {
                                                    const imageUrl = imageUrls[i];
                                                    const parsed = new URL(imageUrl);   
                                                    const extMatch = path.extname(parsed.pathname).split('?')[0];
                                                    const fileExt = extMatch || '.jpg';
                                                    const fileName = `image-${i + 1}${fileExt}`;
                                                    const filePath = path.join(folderPath, fileName);
                                                
                                                    try {
                                                        const res = await fetch(imageUrl);
                                                        const buffer = await res.buffer();
                                                        fs.writeFileSync(filePath, buffer);
                                                        console.log(`✅ Saved: ${fileName}`);
                                                    } catch (err) {
                                                        console.error(`❌ Failed to download ${imageUrl}`, err.message);
                                                    }
                                                }
                                            };
                                            

                                            await downloadImages(carImages)

                                            console.log("\n\nfinished downloading images for all Quatable vehicles")
                                            console.log("now downloading the images things....");
                                            console.log("waiting for 20 seconds downloading the images\n\n");
                                            await page.waitForTimeout(20000)
                                            

                                    }
                                    catch(error){
                                        console.log("Error downloading images ", error.message);
                                        console.error("❌ An unexpected error occurred while downloading images:", error.message);
                                    }

                                }
                            

                    































                                if(prices_length===0){
                                    //If prices length is 0 skip this vehicles process immediately and go to the nextL 
                                    console.log("\n\nIf prices length is 0 skip this vehicles process immediately and go to the next");
                                    continue;
                                }
                                    
                                //Now time to check whether the car_details.Model_code exists in the kra script before adding it to the the all quatablevehiclesjson
                                //Check KRA model number compare to All_vehicles MOdel code if we find a match 
                                const ALL_VEHICLES_JSON_PATH = path.join(os.homedir(), '/.config/beforwardautozieher/usercache/allVehiclesJson.json'); // <--- IMPORTANT: Update this to your JSON file's path

                                console.log("EXCEL FILE PATH ",EXCEL_FILE_PATH);


                                console.log("Each Vechile's Model Code ",car_details['Model Code']);



                                async function checkVehicleModelsAndCRSP(excelFilePath,car_details) {
                                    console.log(`\n--- Starting Vehicle Data Comparison ---`);
                                    console.log(`Excel File: ${excelFilePath}`);
                                    const carModelCode = car_details['Model Code']; // <--- IMPORTANT: Update this to your JSON file's path
                                    console.log("CAr model Code " ,carModelCode);
                                    // console.log(`JSON File: ${allVehiclesJsonPath}`);

                                    // // --- Step 1: Load existing vehicle data from your JSON file ---

                                    const jsonRefno = new Set();


                        
                                    // --- Step 2: Load the Excel workbook and worksheet ---
                                    const workbook = new ExcelJS.Workbook();
                                 

                                    // let matchingVehicles= [];


                                    try {
                                        await workbook.xlsx.readFile(excelFilePath);
                                        // Get the first worksheet. You can also get it by name: workbook.getWorksheet('Sheet1')
                                        const worksheet = workbook.getWorksheet('M.Vehicle CRSP July 2025'); 

                                        if (!worksheet) {
                                            console.error(`❌ Error: Worksheet not found in ${excelFilePath} Ensure it's not empty or specify the correct sheet name/index.`);
                                            return;
                                        }
                                        console.log(`✅ Processing Excel worksheet: "${worksheet.name}"`);

                                        // Get header row to find column indices dynamically
                                        const headerRow = worksheet.getRow(2);


                                        if (!headerRow.values || headerRow.values.length === 0) {
                                            console.error(`❌ Error: Excel sheet appears to have no header row.`);
                                            return;
                                        }

                                        const headers = headerRow.values.map(v => {
                                            if (typeof v === 'string') {
                                                // First, replace any sequence of one or more whitespace characters (including newlines)
                                                // with a single space. Then trim leading/trailing spaces, then convert to uppercase.
                                                return v.replace(/\s+/g, ' ').trim().toUpperCase(); // <--- CRITICAL CHANGE HERE
                                            }
                                            return null;
                                        });

                                        console.log("Cleaned headers:", headers); // Log this to verify the output

                                        console.log("Headears lengths " , headers.length);
                            

                                        // <--- IMPORTANT: Adjust these header names to match your Excel columns exactly! --->
                                        const modelCodeColIndex = headers.indexOf('MODEL NUMBER') ; // +1 for 1-based index
                                        const crspColIndex = headers.indexOf('CRSP (KES.)') ;             // +1 for 1-based index

                                        console.log(modelCodeColIndex);
                                        console.log(crspColIndex);


                                        if (modelCodeColIndex === 0) { // If indexOf returns -1, then +1 makes it 0
                                            console.error(`❌ Error: 'MODEL CODE' column not found in Excel sheet headers. Please check the exact header name.`);
                                            return;
                                        }
                                        if (crspColIndex === 0) {
                                            console.warn(`⚠️ Warning: 'CRSP' column not found in Excel sheet headers. CRSP data will not be extracted.`);
                                        }


                                        // --- Step 3: Iterate through Excel rows and compare ---
                                        // Iterate over rows, skipping the header row (start from row 2)
                                        worksheet.eachRow(async (row, rowNumber) => {
                                            if (rowNumber === 1) return; // Skip header row
                                        
                                            const modelCodeCell = row.getCell(modelCodeColIndex);
                                            const crspCell = crspColIndex ? row.getCell(crspColIndex) : null;
                                        
                                            const excelModelCode = modelCodeCell.value ? String(modelCodeCell.value).trim().toUpperCase() : null;
                                            const excelCRSP = crspCell ? crspCell.value : null;
                                        
                                            if (excelModelCode) {
                                                processedExcelRows++;
                                                // Check if this model code exists in our JSON data Set
                                                if (excelModelCode=== carModelCode.trim().toUpperCase()) {
                                                    // --- Step 1: Load existing vehicle data from your JSON file ---
                                                    console.log("\nMatching Vehicles MOdel codes found in CRSP and this car ", excelModelCode, " and ", carModelCode.trim().toUpperCase());
                                                    console.log("\n")
                                                    
                                                    let jsonVehicles = [];

                                                    try {
                                                        // const jsonData = fs.readFileSync(allVehiclesJsonPath, 'utf8');
                                                        // jsonVehicles = JSON.parse(jsonData);
                                                        // console.log('\n\nLoaded', jsonVehicles.length ,'vehicles from JSON file. ');
                                        
                                                        console.log("Matching Excel Model Code: ", excelModelCode, "car Model Code: ", carModelCode.trim().toUpperCase());
                                        
                                        
                                                        if(jsonRefno.has(car_details['Ref. No.'].trim().toUpperCase())){
                                                            console.log("Vehicle REF NO already exists used, skipping duplicate.", car_details['Ref. No.'].trim().toUpperCase());
                                                            return; // Skip if vehicle already exists
                                        
                                                        }
                                                        else {
                                                            console.log(`Vehicle REf NO not used  ${car_details['Ref. No.'].trim().toUpperCase()}`);
                                                            jsonRefno.add(car_details['Ref. No.'].trim().toUpperCase());
                                                            // console.log("Adding vehicle to the array: ", car_details['Ref. No.'].trim().toUpperCase());
                                                            // vehiclesinJsonarray.push(car_details);    
                                                        
                                                            const pulledExcelCrsp=crspCell.trim()
                                                            console.log("Here is the pulled Excel CrSp =  ", pulledExcelCrsp);

                                                            car_details.crsp=pulledExcelCrsp;
                                                            console.log("just added Excel Current CRSP to the Car_Details ");

                                                            //calculate the total price per vehicle
                                                            async function calculateTotalPrice(crsp,yearMonthOfReg,cnfnclearance,engine_size,fuel_type){
                                                            
                                                                const cleanedEngineSize=engine_size.match(/\d+/g)[0];
                                                                console.log("Cleaned Engine size ", cleanedEngineSize);


                                                                function calculateTotalMonths(registrationDateStr) {
                                                                    const [regYear, regMonth] = registrationDateStr.split('/').map(Number);
                                                                    
                                                                    const now = new Date();
                                                                    const currentYear = now.getFullYear();
                                                                    const currentMonth = now.getMonth() + 1; // getMonth() is 0-indexed

                                                                    // Calculate total months since year 0 for both dates
                                                                    const totalMonthsCurrent = currentYear * 12 + currentMonth;
                                                                    const totalMonthsRegistered = regYear * 12 + regMonth;

                                                                    // The difference gives you the total age in months
                                                                    return totalMonthsCurrent - totalMonthsRegistered;
                                                                }

                                                                const age = calculateTotalMonths(yearMonthOfReg);

                                                                console.log(`The car's age is approximately ${age} months.`);
                                                                

                                                                function getDepreciationRate(age){
                                                                    if(age<=6){
                                                                        return 5;
                                                                    }
                                                                    else if(age>6 && age<=12){
                                                                        return 10;
                                                                    }
                                                                    else if(age>12 && age<=24){
                                                                        return 15;

                                                                    }
                                                                    else if(age>24 && age<=36){
                                                                        return 20;
                                                                        
                                                                    }
                                                                    else if(age>36 && age<=48){
                                                                        return 30;

                                                                    }
                                                                    else if(age>48 && age<=60){
                                                                        return 40;
                                                                        
                                                                    }
                                                                    else if(age>60 && age<=72){
                                                                        return 50;
                                                                        
                                                                    }
                                                                    else if(age>72 && age<=84){
                                                                        return 60;
                                                                        
                                                                    }
                                                                    else if(age>84 && age<=96){
                                                                        return 65;
                                                                        
                                                                    }
                                                                    else if(age>96){
                                                                        console.log("Car AGe is more than 8 years Not allowed IMport to Kenya");
                                                                        return null;
                                                                    }

                                                                }

                                                                const depreciation_rate=getDepreciationRate(age);
                                                                
                                                                console.log("Here is the depreciation Rate ", depreciation_rate)

                                                                const deprecated_value=pulledExcelCrsp*(1-depreciation_rate/100)

                                                                console.log("Here is the Deprecated VAlue ", deprecated_value);

                                                                    // const customs_value=max(deprecated_value,car_details.)
                                                                    // const customs_value=
                                                                    // const import_duty=35%*
                                                                    // const excise_duty=
                                                                    // const VAT=
                                                                    // const IDF=
                                                                    // const RDF=
                                                                    // const NTSA_Reg=







                                                                if(fuel_type.trim().toUpperCase()==="PETROL"|| "GASOLINE" || "HYBRID(PETROL" || "HYBRID(GASOLINE"){
                                                                    if(cleanedEngineSize<1500){
                                                                        console.log("Petrol Engine Size Less that 1500cc")
                                                                    }
                                                                    else if(cleanedEngineSize>1500 && cleanedEngineSize<3000){
                                                                        console.log("Petrol Engine Size More than 1500 but Less that 3000cc")

                                                                    }
                                                                    else if(cleanedEngineSize>3000){
                                                                        console.log("Petrol Engine Size More than 3000cc")

                                                                    }
                                                                    else{
                                                                        console.log("Error Encoutered could not determine the Petrol Engine Size")
                                                                    }
                                                                    
                                                                    
                                                                }
                                                                else if(fuel_type.trim().toUpperCase()==="DIESEL" || "HYBRID(DIESEL)"){
                                                                    if(cleanedEngineSize<1500){
                                                                        console.log("Diesel Engine Size Less that 1500cc")
                                                                    }
                                                                    else if(cleanedEngineSize>1500 && cleanedEngineSize<2500){
                                                                        console.log("Petrol Engine Size More than 1500 but Less that 2500cc")

                                                                    }
                                                                    else if(cleanedEngineSize>2500){
                                                                        console.log("Diesel Engine Size More than 2500cc")

                                                                    }
                                                                    else{
                                                                        console.log("Error Encoutered could not determine the Petrol Engine Size")
                                                                    }
                                                                }
                                                                else if(fuel_type.trim().toUpperCase()==="ELECTRIC"){

                                                                }
                                                                else{
                                                                    "Could not establish the fuel type of the Vehicle Should throw Error "
                                                                }


                                                                

                                                            }



                                                            await calculateTotalPrice(crsp,yearOfReg,cnfnclearance,engine_size,fuel_type);


                                                            console.log("\n About to start download images for....still in CRSP EXCEL SHEET \n", car_details)
                                                            // await downloadImagesFunction(car_details.vehicle_link)
                                                            await downloadImagesFunction(eachvehicle);

                                                            
                                                            // await page.evaluate(()=>{
                                                            //     return new Promise(resolve=>setTimeout(resolve,200000))
                                                            // })
                                                            
                                                            
                                                            
                                                            await page.waitForTimeout(20000)
                                                            
                                                            console.log("\n\n\n wait for 20 seconsd after downloading images before procedding\n")
                                        
                                                            console.log("Downloaded images for the vehicle: ", car_details.car_title);
                                                            console.log("\n\nrowNumber ", rowNumber, " Excel Model Code ", excelModelCode);
                                        
                                                            await page.waitForTimeout(20000)



                                                            // --- SAVE THE CODE TO .json file FOR THE QUATABLE JSON ---
                                                            try {
                                                            // Convert your JavaScript array to a JSON string
                                                                // const jsonData = JSON.stringify(vehiclesinJsonarray, null, 2); // 'null, 2' for pretty-printing (2-space indentation)

                                                                const jsonData = vehiclesinJsonarray; // 'null, 2' for pretty-printing (2-space indentation)
                                                                
                                                                //read the existing JSON file to get the used vehicle links
                                                                let readallvehiclesjson = [];
                                                                try {
                                                                    readallvehiclesjson = fs.readFileSync(quotablevehiclespath, 'utf8');
                                                                    readallvehiclesjson = JSON.parse(readallvehiclesjson);
                                                                    console.log(`\n Successfully read AVAILABLE  QUOTABLE   ${readallvehiclesjson.length} vehicles from QUOTABLE VEHICLES" }`);
                                                            
                                                                    
                                                                    readallvehiclesjson.push(car_details);
                                                                    // Write the JSON string to the file

                                                                    // fs.writeFileSync(, jsonData);
                                                                    // console.log(`\n Successfully saved ${vehiclesinJsonarray.length} vehicles to ${readallvehiclesjson.length}`);
                                                            

                                                                    console.log("PUSH TO QUOTABLE VEHICLES JSON ", readallvehiclesjson.length);
                                                                    // Write the JSON string to the file
                                                                    fs.writeFileSync(quotablevehiclespath, JSON.stringify(readallvehiclesjson,null,2) );
                                                                    console.log(`\n Successfully saved this individual car details to quotablevehicles json file ${readallvehiclesjson.length}`);
                                                                
                                                            
                                                                } catch (error) {
                                                                    console.error(`\n❌ Error reading vehicles from JSON file:`, error);
                                                                }


                                                                 

                                                            } 
                                                            catch (error) {
                                                                console.error(`\n❌ Error saving vehicles to JSON file:`, error);
                                                            }
                                                




                                                        }

                                        
                                        
                                                    } 
                                                    catch (error) {
                                                        console.error(`❌ Error loading or parsing JSON file (${EXCEL_FILE_PATH} and ${car_details["Ref. No."]}):`, error.message);
                                                        console.error("Please ensure it's valid JSON and the file exists.");
                                                        return; // Exit if we can't load the JSON
                                                    }
                                        
                                                    console.log(`✅ Excel Row ${rowNumber}: Model Code "${excelModelCode}" (CRSP: ${excelCRSP || 'N/A'}) matches existing JSON data.`);
                                                
                                                    vehiclesFoundInJson++;
                                                
                                            
                                                } 
                                                else{
                                                    // console.log(`❌ Excel Row ${rowNumber}: Model Code "${excelModelCode}" (CRSP: ${excelCRSP || 'N/A'}) NOT FOUND in JSON data.`);
                                                    vehiclesNotInJson++;
                                                    // Optional: You could collect these unmatched vehicles here
                                                }
                                            }    
                                            else {
                                                // console.log(`Skipping Excel Row ${rowNumber}: No valid Model Code found in this row.`);
                                            }
                                        });

                                        // console.log(`Vehicles found in JSON data: ${vehiclesFoundInJson}`);
                                        // console.log(`Vehicles NOT found in JSON data: ${vehiclesNotInJson}`);
                                        console.log(`--------------------------`);
                                        console.log(`Total rows processed in Excel: ${processedExcelRows}`);
                                        console.log(`\n--- Comparison Summary ---`);
                                        // console.log("Vehicles in JSON ARRAY length  ", vehiclesinJsonarray.length);
                                        // console.log("Vehicles in JSON ARRAY ", vehiclesinJsonarray);






                                                                                   
                                        //push the used vehicle links to the used vehicle links file
                                        //const usedlinksData= 
                                        usedquotablevehiclelinks.push(eachvehicle);
                                        console.log("Here is the already used link for vehicle ", eachvehicle);


                                        // console.log(usedlinksData);
                                        // console.log(allusedvehiclelinks)

                                        // 3. Write the updated data back to the file
                                        // fs.writeFileSync(usedvehiclelinksjson, JSON.stringify(usedlinksData, null, 2));
                                        fs.writeFileSync(usedquotablevehiclelinkspath, JSON.stringify(usedquotablevehiclelinks, null, 2));

                                        console.log(`\n Successfully saved used vehicle link to usedquotablevehiclelinksjson file`);

                                        
                                    }
                                    catch(err){
                                        if(err.name==="TimeoutError"){
                                            console.log("Timeout Error for All Vehicle Links  Details ");
                                            console.log(err);
                                        }
                                        else{
                                            console.log("Different Error Encountered for All Vehicle Links Details ");
                                            console.log(err);
                                        }

                                    }


                                }
                            
                                // --- How to call the function ---
                                // Make sure these paths are correct relative to where you run your script!
                                console.log("This is what is being compared car Details and the CRSP costs " , car_details);

                                checkVehicleModelsAndCRSP(EXCEL_FILE_PATH, car_details);





                                // https://www.beforward.jp/honda/shuttle/by602021/id/11754180/?mfg_year_from=2019

                                console.log("I am in the all inventory Page Waiting for Screenshot to confirm")
                                await page.screenshot({path:path.join(autozieherscreenshots,"allinventorypage.png")})
                                await page.screenshot({path:"./autozieherscreenshots/allinventorypage.png"})
                                
                                
                                
                            }
                            catch(error){
                                console.log("Error encountered  Here is the error type ", error)
                                
                                
                            }


                        }
                    })()
                    
                }
            catch(error){
                console.log("Error encountered  Here is the error type ", error)
            }
       
        }
        catch(error){
            console.log("Error encountered  Here is the error type ", error)
    
        }





        
    })()
    //one hour waiting time         
    // setTimeout(runAutomation, 1 * 60 * 60 * 1000);


    //10 minutes waiting time
    setTimeout(runAutomation,  17 * 60 * 1000);


}    
    
    
    
    
// Start the loop
runAutomation();
    
