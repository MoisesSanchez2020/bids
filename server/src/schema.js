import { z } from "zod";

export const BidSchema = z.object({
  bidNumber: z.string().default(""),
  date: z.string().default(""),
  estimator: z.string().default(""),
  customer: z.string().default(""),
  contact: z.string().default(""),
  phone: z.string().default(""),
  email: z.string().default(""),
  projectName: z.string().default(""),
  projectAddress: z.string().default(""),
  scope: z.string().default(""),
  baseBid: z.number().nullable().default(null),
  rentalPeriodDays: z.number().nullable().default(30),
  monthlyRental: z.number().nullable().default(null),
  pda: z.number().nullable().default(null),
  alternates: z.array(z.object({
    description: z.string(),
    amount: z.number().nullable()
  })).default([]),
  wordingCodes: z.array(z.string()).default([]),
  notes: z.string().default("")
});
