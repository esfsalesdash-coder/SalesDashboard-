import { Router, type IRouter } from "express";
import healthRouter from "./health";
import salesDataRouter from "./salesData";
import sheetsDebugRouter from "./sheetsDebug";

const router: IRouter = Router();

router.use(healthRouter);
router.use(salesDataRouter);
router.use(sheetsDebugRouter);

export default router;
