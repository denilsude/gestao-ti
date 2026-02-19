<?php

namespace App\Domain\Equipment\Entities;

class Transfer
{
    public function __construct(
        public readonly ?int    $id,
        public readonly int     $equipmentId,
        public readonly string  $responsibleUser,
        public readonly int     $sectorId,
        public readonly string  $transferDate,
        public readonly ?string $notes,
        public readonly int     $createdBy,
        public readonly ?int    $updatedBy = null,
    ) {}

    public static function fromArray(array $data): self
    {
        return new self(
            id:              $data['id'] ?? null,
            equipmentId:     $data['equipment_id'],
            responsibleUser: $data['responsible_user'],
            sectorId:        $data['sector_id'],
            transferDate:    $data['transfer_date'],
            notes:           $data['notes'] ?? null,
            createdBy:       $data['created_by'],
            updatedBy:       $data['updated_by'] ?? null,
        );
    }

    public function toArray(): array
    {
        return [
            'equipment_id'     => $this->equipmentId,
            'responsible_user' => $this->responsibleUser,
            'sector_id'        => $this->sectorId,
            'transfer_date'    => $this->transferDate,
            'notes'            => $this->notes,
            'created_by'       => $this->createdBy,
            'updated_by'       => $this->updatedBy,
        ];
    }
}
