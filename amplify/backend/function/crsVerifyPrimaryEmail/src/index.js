"use strict";
var __importDefault = (this && this.__importDefault) || function (mod) {
    return (mod && mod.__esModule) ? mod : { "default": mod };
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.handler = void 0;
// @ts-ignore
const axios_1 = __importDefault(require("axios"));
// @ts-ignore
const dist_1 = require("/opt/dist");
// @ts-ignore
const logger_1 = require("@aws-lambda-powertools/logger");
const logger = new logger_1.Logger({ serviceName: "subscription" });
const handler = async (event) => {
    console.log(`EVENT: ${JSON.stringify(event)}`);
    return await managePrimaryEmail(event);
};
exports.handler = handler;
const managePrimaryEmail = async (event) => {
    let responseData;
    const { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        const accessToken = await getAccessToken(secretValues);
        console.log(" accessToken:", JSON.stringify(accessToken));
        const query = `SELECT "officeEmail" FROM public.workspaces w where w."officeEmail" is not null`;
        const getOfficeEmails = await pool.query(query);
        const officeEmails = getOfficeEmails.rows.map((row) => row.officeEmail);
        const promises = officeEmails.map(async (email) => {
            const url = `${secretValues.microsoftUrl}/users/${email}/calendar`;
            try {
                const response = await axios_1.default.get(url, {
                    headers: {
                        Authorization: `${accessToken}`,
                        "Content-Type": "application/json",
                    },
                });
                console.log("promises ~ response:", response);
                const newPrimaryEmail = response.data.owner.address;
                if (response &&
                    response.data &&
                    newPrimaryEmail.toLowerCase() !== email.toLowerCase()) {
                    const updateQuery = `
          UPDATE public.workspaces
          SET "primaryEmail" = $2 
          WHERE "officeEmail" = $1;`;
                    await pool.query(updateQuery, [email, newPrimaryEmail]);
                    logger.info("response", {
                        data: {
                            message: "Primary email updated successfully",
                            officeEmail: email,
                            primaryEmail: newPrimaryEmail,
                        },
                    }, { function_name: "crsVerifyPrimaryEmail" });
                }
                else {
                    logger.info("response", {
                        data: {
                            message: "Primary email already exists",
                            officeEmail: email,
                            primaryEmail: newPrimaryEmail,
                        },
                    }, { function_name: "crsVerifyPrimaryEmail" });
                }
            }
            catch (error) {
                logger.error("error", {
                    error: error,
                }, { function_name: "crsVerifyPrimaryEmail" });
            }
        });
        await Promise.all(promises);
        (0, dist_1.closeConnection)(pool);
    }
    catch (error) {
        logger.error("error", {
            error: error,
        }, { function_name: "crsVerifyPrimaryEmail" });
        (0, dist_1.closeConnection)(pool);
    }
};
const getAccessToken = async (secretValues) => {
    const tokenResponse = await axios_1.default.post(secretValues.microsoftTokenGenerateUrl, new URLSearchParams({
        client_id: secretValues.clientId,
        scope: secretValues.scope,
        client_secret: secretValues.clientSecret,
        grant_type: secretValues.grantType,
    }), {
        headers: {
            "Content-Type": "application/x-www-form-urlencoded",
        },
    });
    return tokenResponse.data.access_token;
};
