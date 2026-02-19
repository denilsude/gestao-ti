<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\HasMany;

class TypeEquip extends Model
{
    protected $table = 'types_equips';
    protected $fillable = ['name', 'icon', 'active'];
    protected $casts = ['active' => 'boolean'];

    public function equipments(): HasMany
    {
        return $this->hasMany(Equipment::class, 'types_equip_id');
    }

    public function scopeActive($query)
    {
        return $query->where('active', true);
    }
}
