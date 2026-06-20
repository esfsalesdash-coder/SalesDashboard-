import { Router, type IRouter } from "express";
import healthRouter from "./health";
import salesDataRouter from "./salesData";

const router: IRouter = Router();

router.use(healthRouter);
router.use(salesDataRouter);

export default router;
