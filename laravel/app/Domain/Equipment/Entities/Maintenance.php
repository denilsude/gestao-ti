<?php

namespace App\Domain\Equipment\Entities;

class Maintenance
{
    public function __construct(
        public readonly ?int    $id,
        public readonly int     $equipmentId,
        public readonly int     $maintenanceTypeId,
        public readonly ?string $description,
        public readonly ?string $technician,
        public readonly ?string $companyService,
        public readonly string  $status,
        public readonly string  $scheduledDate,
        public readonly ?string $completedDate,
        public readonly ?float  $cost,
        public readonly ?string $notes,
        public readonly int     $createdBy,
        public readonly ?int    $updatedBy = null,
    ) {}

    public static function fromArray(array $data): self
    {
        return new self(
            id:                $data['id'] ?? null,
            equipmentId:       $data['equipment_id'],
            maintenanceTypeId: $data['maintenance_type_id'],
            description:       $data['description'] ?? null,
            technician:        $data['technician'] ?? null,
            companyService:    $data['company_service'] ?? null,
            status:            $data['status'] ?? 'agendada',
            scheduledDate:     $data['scheduled_date'],
            completedDate:     $data['completed_date'] ?? null,
            cost:              $data['cost'] ?? null,
            notes:             $data['notes'] ?? null,
            createdBy:         $data['created_by'],
            updatedBy:         $data['updated_by'] ?? null,
        );
    }

    public function toArray(): array
    {
        return [
            'equipment_id'        => $this->equipmentId,
            'maintenance_type_id' => $this->maintenanceTypeId,
            'description'         => $this->description,
            'technician'          => $this->technician,
            'company_service'     => $this->companyService,
            'status'              => $this->status,
            'scheduled_date'      => $this->scheduledDate,
            'completed_date'      => $this->completedDate,
            'cost'                => $this->cost,
            'notes'               => $this->notes,
            'created_by'          => $this->createdBy,
            'updated_by'          => $this->updatedBy,
        ];
    }
}
