"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.handler = void 0;
const dist_1 = require("/opt/dist");
// @ts-ignore
const logger_1 = require("@aws-lambda-powertools/logger");
const logger = new logger_1.Logger({ serviceName: 'Office' });
const handler = async (event, context) => {
    context.callbackWaitsForEmptyEventLoop = false;
    let responseData;
    try {
        const fieldName = event.fieldName;
        event.body = event.arguments.input;
        console.log('event.body:', event.body);
        event.authorization = event.request.headers['x-api-key'];
        switch (fieldName) {
            case 'isSeatAssignToScreen':
                return isSeatAssignToScreen(event);
            case 'addDeviceDetails':
                return addDeviceDetails(event);
            case 'getOfficeData':
                return getOfficeData(event);
            default:
                return {
                    statusCode: 400,
                    body: JSON.stringify({
                        succes: false,
                        message: 'Unreachable query / mutation',
                    }),
                };
        }
    }
    catch (error) {
        responseData = (0, dist_1.responseWrapper)({ success: false, message: error.message || error, error }, null, null, null, error.statusCode || 400);
    }
    return responseData;
};
exports.handler = handler;
const addDeviceDetails = async (event) => {
    let responseData;
    let { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        let body = event.body;
        let { deviceName, serialNo, deviceIp, deviceMacAddess } = body;
        logger.info('start', { data: body }, { function_name: 'crsOffice_addDeviceDetails' });
        const selcetQuery = `SELECT "serialNumber" FROM "CRS"."devices" WHERE "serialNumber" = $1`;
        const deviceData = await pool.query(selcetQuery, [serialNo]);
        if (deviceData.rowCount !== 0)
            throw new Error(`Device already exists:, ${deviceData.rows[0]}`);
        const inserQuery = `INSERT INTO "CRS"."devices"("name","serialNumber","deviceIp","deviceMacAddress")
                      VALUES ($1, $2, $3, $4)`;
        const data = await pool.query(inserQuery, [
            deviceName,
            serialNo,
            deviceIp,
            deviceMacAddess,
        ]);
        logger.info('response', { data: 'device added' }, { function_name: 'crsOffice_addDeviceDetails' });
        responseData = (0, dist_1.responseWrapper)(null, {
            success: true,
            message: 'device added',
        }, null, null);
    }
    catch (error) {
        console.log('error:', JSON.stringify(error));
        responseData = (0, dist_1.responseWrapper)({ success: false, message: error.message }, null, null, null, error.statusCode || 400);
    }
    (0, dist_1.closeConnection)(pool);
    return responseData;
};
const isSeatAssignToScreen = async (event) => {
    let responseData;
    let { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        let body = event.body;
        let { currentDate, email } = body;
        logger.info('start', { data: body }, { function_name: 'crsOfficeScreen_isSeatAssignToScreen' });
        if (!email || !email.trim())
            throw new Error('Please enter valid email');
        let data = [];
        data = await (0, dist_1.getNamePlate)(pool, currentDate, email.trim());
        logger.info('response', {
            data: {
                success: true,
                data: data,
            },
        }, { function_name: 'crsOfficeScreen_isSeatAssignToScreen' });
        responseData = (0, dist_1.responseWrapper)(null, {
            success: true,
            data: data,
        }, null, null);
    }
    catch (error) {
        logger.error('error', {
            error: error,
        }, { function_name: 'crsOfficeScreen_isSeatAssignToScreen' });
        responseData = (0, dist_1.responseWrapper)({ success: false, message: error.message }, null, null, null, error.statusCode || 400);
    }
    (0, dist_1.closeConnection)(pool);
    return responseData;
};
const getOfficeData = async (event) => {
    let responseData;
    let { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        let body = event.body;
        let { workspaceId, currentDate, currentTime } = body, data = [];
        logger.info('start', { data: body }, { function_name: 'crsOfficeScreen_getOfficeData' });
        // const startOfDate = `${currentDate} 00:01:00`;
        const endOfDate = `${currentDate} 23:59:00`;
        const meetingQuery = `
select * from "CRS".meeting m where m."workspaceId" = '${workspaceId}' and "isDraft"=false
and 
(
("meetingStartDate" between ('${currentTime}') and ('${endOfDate}'  at time zone 'UTC'))
OR 
("meetingEndDate" between ('${currentTime}') and ('${endOfDate}'  at time zone 'UTC'))
or
(
 ' ${currentTime}' between "meetingStartDate" and "meetingEndDate" 
)
or
(
 '${endOfDate}' at time zone 'UTC' between "meetingStartDate" and "meetingEndDate" 
)
)order by "meetingStartDate" asc;`;
        let meetingData = await pool.query(meetingQuery);
        meetingData = meetingData.rows;
        console.log('meetingData:', JSON.stringify(meetingData));
        if (meetingData.length > 0) {
            const flexOfficeQuery = `
   SELECT
   COALESCE(date_part('year', age(now(), w."hireDate")), 0) AS experience,
    w.firstname AS firstName,
    w.lastname AS lastName,
    w.photo AS "employeeImage",
    w.department AS department,
    w.employeeid As "employeeId"
FROM 
    public.workers w
WHERE 
    w.email = '${meetingData[0].organizedEmail}'
ORDER BY 
    w.employeeid, w."hireDate" DESC;  
`;
            console.log('flexOfficeQuery:', flexOfficeQuery);
            data = await pool.query(flexOfficeQuery);
            data = data.rows;
            let icons = await pool.query(`select i.id ,i."name" ,i."imageUrl" ,i.customizable  from public."employeeIcon" ei
    inner join public.icons i on i.id = ei."pinId" and i.active = true
    where ei."employeeId" = ${data[0]['employeeId']}  and ei.active = true;`);
            icons = icons.rows;
            data[0]['icons'] = icons;
            let screenPlaceHolderQuery = `select *, string_to_array(sph."type",'-') as "experienceArray"  from "CRS"."screenPlaceHolders" as sph where (sph."name" ='experienceIcon') and (sph."active" =true);`;
            let screenPlaceHolders = await pool.query(screenPlaceHolderQuery);
            screenPlaceHolders = screenPlaceHolders.rows;
            screenPlaceHolders = screenPlaceHolders.filter((obj) => {
                if (data[0].employeeId &&
                    obj.name === 'experienceIcon' &&
                    ((Number(obj.experienceArray[0]) <= data[0].experience &&
                        (obj.experienceArray[1] === '' ||
                            Number(obj.experienceArray[1]) >= data[0].experience)) ||
                        (data[0].experience === null &&
                            obj.experienceArray.includes('0')))) {
                    return obj;
                }
                else if (obj.name !== 'experienceIcon') {
                    return obj;
                }
            });
            data[0]['screenPlaceHolders'] = screenPlaceHolders;
        }
        logger.info('response', {
            data: {
                success: true,
                data: data[0],
            },
        }, { function_name: 'crsOfficeScreen_getOfficeData' });
        responseData = (0, dist_1.responseWrapper)(null, {
            success: true,
            data: data[0],
        }, null, null);
    }
    catch (error) {
        console.log('error:', error);
        logger.error('error', {
            error: error,
        }, { function_name: 'crsOfficeScreen_getOfficeData' });
        responseData = (0, dist_1.responseWrapper)({ success: false, message: error.message }, null, null, null, error.statusCode || 400);
    }
    (0, dist_1.closeConnection)(pool);
    return responseData;
};
