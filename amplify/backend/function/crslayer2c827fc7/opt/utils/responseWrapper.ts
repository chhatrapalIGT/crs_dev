// @ts-ignore
exports.responseWrapper = (
  errorMessage: string | null = null,
  body: any,
  name: string,
  origin: string,
  statusCode: number = 200
): responseData => {
  let data: any = {};

  if (errorMessage === null) {
    data = body;
  } else {
    data = errorMessage;
  }

  if (
    data &&
    data.message &&
    (data.message.includes("TokenExpiredError") || statusCode == 403)
  ) {
    return {
      statusCode: 403,
      body: {
        success: false,
        message: data.message || "Your token is expired",
      },
      headers: {
        "Access-Control-Allow-Origin": "*",
        "X-Frame-Options": "DENY",
        "Cache-control": "no-store",
        Pragma: "no-cache",
        "Content-Security-Policy": "default-src https:",
      },
    };
  } else {
    return {
      statusCode: statusCode,
      body: data,
      headers: {
        "Access-Control-Allow-Origin": "*",
        "X-Frame-Options": "DENY",
        "Cache-control": "no-store",
        Pragma: "no-cache",
        "Content-Security-Policy": "default-src https:",
      },
    };
  }
};

interface responseData {
  statusCode: number;
  body: {
    success: boolean;
    message: string;
  };
  headers: {
    "Access-Control-Allow-Origin": string;
    "X-Frame-Options": string;
    "Cache-control": string;
    Pragma: string;
    "Content-Security-Policy": string;
  };
}
