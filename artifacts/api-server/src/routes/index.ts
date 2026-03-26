import { Router, type IRouter } from "express";
import healthRouter from "./health";
import excelRouter from "./excel";

const router: IRouter = Router();

router.use(healthRouter);
router.use("/excel", excelRouter);

export default router;
